/***** CONFIG *****/
const BOTPRESS_BASE_URL = 'https://api.botpress.cloud'
const BOTPRESS_BOT_ID = 'fd1bdba9-e761-4e4a-8a21-56c0769b28a1'
const BOTPRESS_TABLE = 'servicesTable'

// Sheet tab and exact headers (update your sheet to match)
const SHEET_NAME = 'Services'
const COLS = ['service_id', 'service', 'duration_min', 'price', 'available']

/***** TOKEN & HEADERS *****/
function getToken() {
  const t = PropertiesService.getScriptProperties().getProperty('BOTPRESS_TOKEN')
  if (!t) throw new Error('Missing BOTPRESS_TOKEN in Script Properties')
  return t
}
function authHeaders(json = true) {
  const h = {
    Authorization: `Bearer ${getToken()}`,
    'x-bot-id': BOTPRESS_BOT_ID
  }
  if (json) h['Content-Type'] = 'application/json'
  return h
}

/***** MENU *****/
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Botpress Sync')
    .addItem('Sync Services to Botpress', 'syncServices')
    .addToUi()
}

/***** MAIN SYNC (UPSERT BY service_id) *****/
function syncServices() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME)
  if (!sheet) throw new Error(`Sheet "${SHEET_NAME}" not found`)

  const values = sheet.getDataRange().getValues()
  if (values.length < 2) {
    SpreadsheetApp.getUi().alert('No data rows found.')
    return
  }

  const header = values[0].map(String)
  const rows = values.slice(1)

  // Validate headers
  const idx = COLS.map(c => header.indexOf(c))
  const missing = COLS.filter((c, i) => idx[i] === -1)
  if (missing.length) throw new Error(`Missing required columns: ${missing.join(', ')}`)

  // Build normalized payloads
  const payloads = rows
    .map(r => {
      const obj = {}
      COLS.forEach((c, i) => obj[c] = r[idx[i]])
      obj.service_id = toInt(obj.service_id, null)              // required key
      obj.service = String((obj.service || '')).trim()
      obj.duration_min = toNumber(obj.duration_min, 0)
      obj.price = toNumber(obj.price, null)
      obj.available = toBoolean(obj.available)
      return obj
    })
  const validPayloads = payloads.filter(p => p.service_id !== null) // require numeric service_id
  const skippedPayloads = payloads.filter(p => p.service_id === null) // track skipped rows

  // Fetch existing rows and index by service_id
  const existing = findAllRows()
  const bySvcId = new Map()
  for (const row of existing) {
    if (row && typeof row.service_id !== 'undefined' && row.service_id !== null) {
      bySvcId.set(Number(row.service_id), row)
    }
  }

  let created = 0, updated = 0, skipped = skippedPayloads.length, errors = 0

  for (const p of validPayloads) {
    try {
      p.service = String(p.service || '').trim()
      const prev = bySvcId.get(Number(p.service_id))

      if (prev && prev.id != null) {
        const updateResult = batchUpdate([{ id: prev.id, ...p }])
        if (updateResult.success) updated++
        else throw new Error(updateResult.error || 'Update failed')
      } else {
        const createdRow = createRow(p)
        if (createdRow && createdRow.id != null && createdRow.service_id != null) {
          bySvcId.set(Number(createdRow.service_id), createdRow)
          created++
        } else {
          throw new Error('Invalid response from create')
        }
      }
    } catch (e) {
      errors++
      const msg = e && e.message ? e.message : String(e)
      console.error(`SYNC ERROR service_id=${p.service_id}, service="${p.service}": ${msg}`)
    }
  }

  SpreadsheetApp.getUi().alert(
    `Sync complete.\nCreated: ${created}\nUpdated: ${updated}\nSkipped: ${skipped}\nErrors: ${errors}`
  )
}

/***** HELPERS *****/
function toBoolean(v) {
  if (typeof v === 'boolean') return v
  const s = String(v || '').trim().toLowerCase()
  if (s === '') return true
  return s === 'true' || s === 'yes' || s === 'y' || s === '1'
}
function toNumber(v, fallback) {
  if (v === null || v === undefined || v === '') return fallback
  const n = Number(v)
  return Number.isFinite(n) ? n : fallback
}
function toInt(v, fallback) {
  if (v === null || v === undefined || v === '') return fallback
  const n = parseInt(v, 10)
  return Number.isFinite(n) ? n : fallback
}

/***** TABLES API (new style) *****/
function findAllRows() {
  const url = `${BOTPRESS_BASE_URL}/v1/tables/${encodeURIComponent(BOTPRESS_TABLE)}/rows/find`
  const body = { filter: {}, limit: 500, offset: 0 }
  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    headers: authHeaders(true),
    payload: JSON.stringify(body),
    muteHttpExceptions: true
  })
  const code = res.getResponseCode()
  const txt = res.getContentText()
  if (code >= 200 && code < 300) {
    const parsed = JSON.parse(txt)
    return Array.isArray(parsed?.rows) ? parsed.rows : []
  }
  throw new Error(`Find rows failed: ${code} ${txt}`)
}

function createRow(payload) {
  const url = `${BOTPRESS_BASE_URL}/v1/tables/${encodeURIComponent(BOTPRESS_TABLE)}/rows`
  const body = { rows: [payload], waitComputed: true }
  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    headers: authHeaders(true),
    payload: JSON.stringify(body),
    muteHttpExceptions: true
  })
  const code = res.getResponseCode()
  const txt = res.getContentText()
  if (code >= 200 && code < 300) {
    const parsed = JSON.parse(txt)
    // API returns { rows: [...], warnings?, errors? }
    const row = Array.isArray(parsed?.rows) ? parsed.rows[0] : null
    if (row) return row
    throw new Error(`Create returned no rows: ${txt}`)
  }
  throw new Error(`Create failed: ${code} ${txt}`)
}


function batchUpdate(rows) {
  if (!Array.isArray(rows) || rows.length === 0) return { success: false, error: 'No rows to update' }
  const url = `${BOTPRESS_BASE_URL}/v1/tables/${encodeURIComponent(BOTPRESS_TABLE)}/rows`
  const body = { rows }
  const res = UrlFetchApp.fetch(url, {
    method: 'put',
    headers: authHeaders(true),
    payload: JSON.stringify(body),
    muteHttpExceptions: true
  })
  const code = res.getResponseCode()
  const txt = res.getContentText()
  if (code >= 200 && code < 300) return { success: true }
  return { success: false, error: `Update failed: ${code} ${txt}` }
}

/***** QUICK TESTS (optional) *****/
function testTablesList() {
  const url = `${BOTPRESS_BASE_URL}/v1/tables`
  const res = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: authHeaders(false),
    muteHttpExceptions: true
  })
  Logger.log(res.getResponseCode() + ' ' + res.getContentText())
}
function testFindRows() {
  Logger.log(findAllRows())
}