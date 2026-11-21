// Gmail ingestion for LenDenClub wallet, order, disbursement, and repayment mail.
importScripts('lib/xlsx.full.min.js');

const DB_NAME = 'LendenTrackerDB';
const DB_VERSION = 2;
const norm = value => String(value ?? '').normalize('NFKD').toLowerCase().replace(/[^a-z0-9]/g, '');

function getAuthToken(interactive = true) {
  return new Promise((resolve, reject) => {
    chrome.identity.getAuthToken({ interactive }, token => {
      if (chrome.runtime.lastError) reject(new Error(chrome.runtime.lastError.message));
      else resolve(token);
    });
  });
}

function openDB() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onerror = () => reject(request.error);
    request.onsuccess = () => {
      request.result.onversionchange = () => request.result.close();
      resolve(request.result);
    };
    request.onupgradeneeded = event => {
      const db = event.target.result;
      const tx = event.target.transaction;
      const loans = db.objectStoreNames.contains('loans') ? tx.objectStore('loans') : db.createObjectStore('loans', { keyPath: 'loanId' });
      if (!loans.indexNames.contains('orderId')) loans.createIndex('orderId', 'orderId', { unique: false });
      if (!db.objectStoreNames.contains('orders')) db.createObjectStore('orders', { keyPath: 'orderId' });
      const payouts = db.objectStoreNames.contains('dailyPayouts') ? tx.objectStore('dailyPayouts') : db.createObjectStore('dailyPayouts', { keyPath: 'id' });
      if (!payouts.indexNames.contains('date')) payouts.createIndex('date', 'date', { unique: false });
      if (!db.objectStoreNames.contains('walletCredits')) db.createObjectStore('walletCredits', { keyPath: 'id' });
      const repayments = db.objectStoreNames.contains('repayments') ? tx.objectStore('repayments') : db.createObjectStore('repayments', { keyPath: 'id' });
      if (!repayments.indexNames.contains('loanId')) repayments.createIndex('loanId', 'loanId', { unique: false });
      if (!repayments.indexNames.contains('creditDate')) repayments.createIndex('creditDate', 'creditDate', { unique: false });
    };
  });
}

async function dbGet(storeName, key) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, 'readonly');
    const req = tx.objectStore(storeName).get(key);
    req.onsuccess = () => resolve(req.result ?? null);
    req.onerror = () => reject(req.error);
  });
}

async function dbUpsert(storeName, data) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, 'readwrite');
    tx.objectStore(storeName).put(data);
    tx.oncomplete = () => resolve(data);
    tx.onerror = () => reject(tx.error);
    tx.onabort = () => reject(tx.error || new Error(`Transaction aborted for ${storeName}`));
  });
}

async function dbGetAllByIndex(storeName, indexName, value) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const req = db.transaction(storeName, 'readonly').objectStore(storeName).index(indexName).getAll(value);
    req.onsuccess = () => resolve(req.result || []);
    req.onerror = () => reject(req.error);
  });
}

function getDateQuery(daysAgo) {
  const d = new Date();
  d.setDate(d.getDate() - daysAgo);
  return `after:${d.getFullYear()}/${String(d.getMonth() + 1).padStart(2, '0')}/${String(d.getDate()).padStart(2, '0')}`;
}

async function syncLenDenEmails(mode = 'daily', customDays = 2) {
  const token = await getAuthToken(true);
  const days = mode === 'first' ? 365 : (mode === 'manual' ? Math.min(365, Math.max(1, Number(customDays) || 2)) : 2);
  const query = encodeURIComponent(`from:noreply@lendenclub.com ${getDateQuery(days)}`);
  const base = `https://gmail.googleapis.com/gmail/v1/users/me/messages?q=${query}`;
  const summaries = [];
  let pageToken;
  do {
    const response = await fetch(`${base}${pageToken ? `&pageToken=${encodeURIComponent(pageToken)}` : ''}&maxResults=100`, { headers: { Authorization: `Bearer ${token}` } });
    if (!response.ok) throw new Error(`Gmail search failed (${response.status}): ${await response.text()}`);
    const page = await response.json();
    summaries.push(...(page.messages || []));
    pageToken = page.nextPageToken;
  } while (pageToken);

  // internalDate is authoritative for ordering. A local set avoids parsing the
  // same message more than once when Gmail returns overlapping pages.
  const unique = [...new Map(summaries.map(message => [message.id, message])).values()];
  const loaded = [];
  for (const summary of unique) {
    const response = await fetch(`https://gmail.googleapis.com/gmail/v1/users/me/messages/${summary.id}?format=full`, { headers: { Authorization: `Bearer ${token}` } });
    if (!response.ok) {
      console.error(`[LenDen sync] Could not read message ${summary.id}: HTTP ${response.status}`);
      continue;
    }
    loaded.push(await response.json());
  }
  loaded.sort((a, b) => Number(a.internalDate || 0) - Number(b.internalDate || 0));

  let recognized = 0, failed = 0;
  for (const message of loaded) {
    try {
      const result = await parseAndStoreEmail(message, token);
      if (result.recognized) recognized++;
      else console.warn(`[LenDen sync] Unrecognized email; skipped and continuing.`, { id: message.id, subject: result.subject });
      failed += result.failures || 0;
    } catch (error) {
      failed++;
      console.error(`[LenDen sync] Email failed; continuing with next email.`, { id: message.id, error: error.message || String(error) });
    }
  }
  if (mode === 'first') chrome.storage.local.set({ hasCompletedFirstSync: true });
  return { success: true, count: loaded.length, recognized, failed };
}

function decodeBase64Url(input, asBytes = false) {
  if (!input) return asBytes ? new Uint8Array() : '';
  let base64 = String(input).replace(/-/g, '+').replace(/_/g, '/');
  base64 += '='.repeat((4 - base64.length % 4) % 4);
  const binary = atob(base64);
  if (asBytes) return Uint8Array.from(binary, char => char.charCodeAt(0));
  const bytes = Uint8Array.from(binary, char => char.charCodeAt(0));
  return new TextDecoder('utf-8').decode(bytes);
}

function headerValue(headers, wanted) {
  const header = (headers || []).find(item => item.name.toLowerCase() === wanted.toLowerCase());
  if (!header) return '';
  try { return decodeURIComponent(escape(header.value)); } catch (_) { return header.value || ''; }
}

function walkParts(parts, found = []) {
  for (const part of parts || []) {
    if (part.filename && part.body?.attachmentId) found.push({ filename: part.filename, attachmentId: part.body.attachmentId });
    if (part.parts) walkParts(part.parts, found);
  }
  return found;
}

function collectBody(payload) {
  const texts = [];
  const visit = part => {
    if (part.mimeType === 'text/plain' && part.body?.data) texts.push(decodeBase64Url(part.body.data));
    for (const child of part.parts || []) visit(child);
  };
  visit(payload || {});
  return texts.join('\n').replace(/\s+/g, ' ').trim();
}

function parseMoney(value) {
  if (typeof value === 'number') return Number.isFinite(value) ? value : null;
  const clean = String(value ?? '').replace(/[₹,\s]/g, '').replace(/[^0-9.+-]/g, '');
  if (!clean) return null;
  const amount = Number(clean);
  return Number.isFinite(amount) ? amount : null;
}

function parsePositiveNumber(value) {
  const parsed = parseMoney(value);
  return parsed != null && parsed > 0 ? parsed : null;
}

function parseDate(value) {
  if (value == null || value === '') return null;
  if (value instanceof Date) return Number.isNaN(value.getTime()) ? null : { y: value.getFullYear(), m: value.getMonth(), d: value.getDate() };
  if (typeof value === 'number' && typeof XLSX !== 'undefined') {
    const d = XLSX.SSF.parse_date_code(value);
    return d ? { y: d.y, m: d.m - 1, d: d.d } : null;
  }
  const s = String(value).trim();
  let match = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/); // ISO subject date: YYYY-MM-DD
  if (match) return validDate(+match[1], +match[2] - 1, +match[3]);
  match = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})/); // LenDen report dates: DD/MM/YYYY
  if (match) {
    let year = +match[3];
    if (year < 100) year += 2000;
    return validDate(year, +match[2] - 1, +match[1]);
  }
  const d = new Date(s);
  return Number.isNaN(d.getTime()) ? null : { y: d.getFullYear(), m: d.getMonth(), d: d.getDate() };
}

function validDate(y, m, d) {
  const date = new Date(y, m, d);
  return date.getFullYear() === y && date.getMonth() === m && date.getDate() === d ? { y, m, d } : null;
}

function findHeaderRow(matrix, requiredHeader) {
  return matrix.findIndex(row => (row || []).some(cell => norm(cell) === norm(requiredHeader)));
}

function matrixToRows(matrix, headerIndex) {
  const headers = (matrix[headerIndex] || []).map(cell => String(cell ?? '').trim());
  return matrix.slice(headerIndex + 1).filter(row => row && row.some(cell => cell != null && cell !== '')).map(row => {
    const result = {};
    headers.forEach((header, index) => { if (header) result[header] = row[index] ?? null; });
    return result;
  });
}

function pick(row, candidates) {
  const entries = Object.entries(row || {});
  const byNorm = new Map(entries.map(([key, value]) => [norm(key), value]));
  for (const candidate of candidates) {
    const value = byNorm.get(norm(candidate));
    if (value !== undefined && value !== null && value !== '') return value;
  }
  for (const candidate of candidates) {
    const candidateNorm = norm(candidate);
    if (candidateNorm.length < 4) continue;
    const match = entries.find(([key]) => norm(key).includes(candidateNorm));
    if (match && match[1] != null && match[1] !== '') return match[1];
  }
  return null;
}

function dateKey(date) { return date.y * 12 + date.m; }
function plusMonths(date, count) {
  const first = new Date(date.y, date.m + count, 1);
  return { y: first.getFullYear(), m: first.getMonth(), d: 1 };
}
function nextDate(date) {
  const next = new Date(date.y, date.m, date.d + 1);
  return { y: next.getFullYear(), m: next.getMonth(), d: next.getDate() };
}

function monthlyStartDate(disbursedDate) {
  // LenDenClub FAQ in the successful lending email: on/before the 20th starts
  // next month; after the 20th starts the month after next, always on day 1.
  return plusMonths(disbursedDate, disbursedDate.d <= 20 ? 1 : 2);
}

// Retain the app's existing illustrative projection. The email gives the
// schedule start rules but not a complete daily-loan or platform-fee contract.
const TENURE_FACTOR = { 2: 1.010, 3: 2.043, 4: 3.16, 5: 4.016, 6: 5.115 };
function buildMonthlyProjection(amount, tenure, ratePercent, disbursedDate, startDate) {
  if (!amount || !tenure || !startDate) return {};
  const rate = ratePercent / 100;
  const stubDays = Math.max(0, Math.round((Date.UTC(startDate.y, startDate.m, startDate.d) - Date.UTC(disbursedDate.y, disbursedDate.m, disbursedDate.d)) / 86400000));
  const total = amount * (1 + rate * (stubDays / 365 + (TENURE_FACTOR[tenure] ?? (tenure - 1)) / 12));
  const principal = amount / tenure;
  const installment = total / tenure;
  const fee = principal * (tenure > 3 ? 0.03 : 0.01);
  const schedule = {};
  for (let i = 0; i < tenure; i++) {
    schedule[dateKey(plusMonths(startDate, i))] = { pr: principal, pay: installment, fee, bank: installment - fee, net: installment - fee - principal, paid: false, estimated: true };
  }
  return schedule;
}

function classifyEmail(subject, attachments) {
  const s = norm(subject);
  if (s.includes('creditedtoyourlendenclubaccount') || (s.includes('credited') && s.includes('account'))) return 'wallet-credit';
  if (s.includes('investmentorder') && (s.includes('created') || s.includes('successfullycreated'))) return 'order-created';
  if (s.includes('confirmationofsuccessfulmanuallending') || s.includes('successfulmanuallending')) return 'disbursement';
  if (s.includes('repaymentreport') || attachments.some(file => /^repayment_report.*\.(xlsx|xls|csv)$/i.test(file.filename))) return 'repayment-report';
  return 'unknown';
}

async function parseAndStoreEmail(message, token) {
  const payload = message.payload || {};
  const subject = headerValue(payload.headers, 'Subject');
  const sentAt = new Date(Number(message.internalDate || Date.now())).toISOString();
  const attachments = walkParts([payload]);
  const type = classifyEmail(subject, attachments);
  if (type === 'unknown') return { recognized: false, subject };

  let failures = 0;
  if (type === 'wallet-credit') {
    const body = collectBody(payload);
    const amountMatch = body.match(/(?:amount\s+of\s*)?₹\s*([\d,]+(?:\.\d{1,2})?)[^\n]{0,80}credited/i) || body.match(/₹\s*([\d,]+(?:\.\d{1,2})?)[^\n]{0,80}credited/i);
    const amount = amountMatch ? parseMoney(amountMatch[1]) : null;
    if (!amount || amount <= 0) throw new Error('Wallet credit email did not contain a valid credited amount');
    await dbUpsert('walletCredits', { id: message.id, amount, currency: 'INR', creditedAt: sentAt, source: 'gmail', subject });
    return { recognized: true, failures };
  }

  if (type === 'order-created') {
    const body = collectBody(payload);
    const orderId = (body.match(/Order\s*ID\s*:\s*#?([A-Za-z0-9-]+)/i) || subject.match(/Order\s*ID\s*[:_]?\s*#?([A-Za-z0-9-]+)/i) || [])[1];
    const amountMatch = subject.match(/investment\s+order\s+of\s*₹?\s*([\d,]+(?:\.\d{1,2})?)/i) || body.match(/order\s+of\s*₹?\s*([\d,]+(?:\.\d{1,2})?)/i);
    const amount = amountMatch ? parseMoney(amountMatch[1]) : null;
    if (!orderId || !amount || amount <= 0) throw new Error('Order email was missing a valid order ID or order amount');
    const dateMatch = body.match(/Order\s*Date\s*:\s*([^\n.]+)/i);
    const orderDate = dateMatch ? parseDate(dateMatch[1]) : { y: new Date(sentAt).getFullYear(), m: new Date(sentAt).getMonth(), d: new Date(sentAt).getDate() };
    const countMatch = body.match(/across\s+(\d+)\s+loans/i);
    const dailyMatch = body.match(/Daily\s+(\d+)/i);
    const monthlyMatch = body.match(/Monthly\s+(\d+)/i);
    const existing = await dbGet('orders', orderId);
    await dbUpsert('orders', {
      ...(existing || {}), orderId, orderDate, amount, loanCount: countMatch ? Number(countMatch[1]) : existing?.loanCount ?? null,
      dailyLoanCount: dailyMatch ? Number(dailyMatch[1]) : existing?.dailyLoanCount ?? null,
      monthlyLoanCount: monthlyMatch ? Number(monthlyMatch[1]) : existing?.monthlyLoanCount ?? null,
      status: existing?.status || 'PENDING_DISBURSEMENT', createdAt: existing?.createdAt || sentAt,
      sourceMessageId: message.id, source: 'gmail_order_email', updatedAt: new Date().toISOString()
    });
    return { recognized: true, failures };
  }

  if (type === 'disbursement') {
    const dateMatch = subject.match(/(\d{4}-\d{1,2}-\d{1,2})/);
    const disbursedDate = dateMatch ? parseDate(dateMatch[1]) : null;
    if (!disbursedDate) throw new Error('Disbursement subject did not contain the expected YYYY-MM-DD date');
    const loanAttachments = attachments.filter(file => /^bulk_lending_details_\d+\.(xlsx|xls|csv)$/i.test(file.filename));
    if (!loanAttachments.length) throw new Error('Disbursement email had no bulk_lending_details_<orderId> spreadsheet');
    for (const attachment of loanAttachments) {
      const orderId = attachment.filename.match(/^bulk_lending_details_(\d+)\./i)?.[1];
      try {
        const count = await processDisbursementAttachment(message.id, attachment, token, orderId, disbursedDate);
        if (!count) console.warn(`[LenDen sync] No valid loan rows in ${attachment.filename}`);
      } catch (error) {
        failures++;
        console.error(`[LenDen sync] Failed disbursement attachment; continuing.`, { filename: attachment.filename, error: error.message || String(error) });
      }
    }
    return { recognized: true, failures };
  }

  if (type === 'repayment-report') {
    const reports = attachments.filter(file => /^repayment_report.*\.(xlsx|xls|csv)$/i.test(file.filename));
    if (!reports.length) throw new Error('Repayment email did not include Repayment_Report attachment');
    for (const report of reports) {
      try { await processRepaymentAttachment(message.id, report, token); }
      catch (error) {
        failures++;
        console.error(`[LenDen sync] Failed repayment attachment; continuing.`, { filename: report.filename, error: error.message || String(error) });
      }
    }
    return { recognized: true, failures };
  }
  return { recognized: false, subject };
}

async function downloadAttachment(messageId, attachment, token) {
  const response = await fetch(`https://gmail.googleapis.com/gmail/v1/users/me/messages/${messageId}/attachments/${attachment.attachmentId}`, { headers: { Authorization: `Bearer ${token}` } });
  if (!response.ok) throw new Error(`Attachment download failed (${response.status})`);
  const result = await response.json();
  if (!result.data) throw new Error('Attachment response had no file data');
  const bytes = decodeBase64Url(result.data, true);
  return XLSX.read(bytes, { type: 'array', cellDates: true });
}

function readSheetRows(workbook, requiredHeader) {
  for (const sheetName of workbook.SheetNames) {
    const matrix = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1, defval: null, raw: true });
    const headerIndex = findHeaderRow(matrix, requiredHeader);
    if (headerIndex >= 0) return matrixToRows(matrix, headerIndex);
  }
  throw new Error(`No spreadsheet header matching "${requiredHeader}" was found`);
}

async function processDisbursementAttachment(messageId, attachment, token, orderId, disbursedDate) {
  const workbook = await downloadAttachment(messageId, attachment, token);
  const rows = readSheetRows(workbook, 'Loan ID');
  let saved = 0;
  const order = await dbGet('orders', orderId);
  for (const row of rows) {
    const rawId = pick(row, ['Loan ID']);
    const loanId = String(rawId ?? '').trim().toUpperCase();
    if (!loanId || norm(loanId) === 'loanid') continue;
    const amount = parsePositiveNumber(pick(row, ['Lent Amount (₹)', 'Lent Amount', 'Invested Amount', 'Disbursed Amount']));
    const tenure = parsePositiveNumber(pick(row, ['Tenure (Months)', 'Tenure (in months)', 'Tenure']));
    let ratePercent = parseMoney(pick(row, ['Interest Rate (%)', 'Interest Rate (% p.a.)', 'Interest Rate']));
    // Some workbooks store a percent-formatted Excel cell as a fraction (0.18
    // for 18%) while others store the displayed number (18).
    if (ratePercent != null && ratePercent > 0 && ratePercent <= 1) ratePercent *= 100;
    const typeRaw = String(pick(row, ['Repayment Type', 'Loan Type']) || '').trim().toLowerCase();
    const repaymentType = /daily/.test(typeRaw) ? 'DAILY' : (/monthly|month/.test(typeRaw) ? 'MONTHLY' : null);
    const errors = [];
    if (!amount) errors.push('amount');
    if (!tenure || !Number.isInteger(tenure)) errors.push('tenure');
    if (ratePercent == null || ratePercent < 0) errors.push('interest rate');
    if (!repaymentType) errors.push('repayment type');
    if (errors.length) {
      console.warn(`[LenDen sync] Skipping invalid disbursed loan row (${errors.join(', ')}).`, { loanId, filename: attachment.filename, row });
      continue;
    }

    const startDate = repaymentType === 'MONTHLY' ? monthlyStartDate(disbursedDate) : nextDate(disbursedDate);
    const existing = await dbGet('loans', loanId);
    const projection = repaymentType === 'MONTHLY' ? buildMonthlyProjection(amount, tenure, ratePercent, disbursedDate, startDate) : {};
    const actualInstallments = Object.fromEntries(Object.entries(existing?.inst || {}).filter(([, item]) => item?.paid && !item.estimated));
    const inst = { ...projection, ...actualInstallments };
    const loan = {
      ...(existing || {}), loanId, orderId, amountLent: amount, disbursedAmount: amount, tenure,
      interestRate: ratePercent, repaymentType, disbursedDate, repaymentStartDate: startDate,
      status: existing?.status || 'ACTIVE', paidCount: existing?.paidCount || 0,
      inst: Object.keys(existing?.inst || {}).length ? existing.inst : inst,
      scheduleBasis: repaymentType === 'MONTHLY' ? (existing?.scheduleBasis || 'estimated_projection') : 'daily_projection_not_available',
      source: `email_attachment_${attachment.filename}`, sourceMessageId: messageId, updatedAt: new Date().toISOString()
    };
    await dbUpsert('loans', loan);
    saved++;
  }

  const orderLoans = await dbGetAllByIndex('loans', 'orderId', orderId);
  const previous = await dbGet('orders', orderId);
  await dbUpsert('orders', {
    ...(previous || {}), orderId, orderDate: previous?.orderDate || null, amount: previous?.amount ?? null,
    status: 'DISBURSED', disbursedLoanCount: orderLoans.length, disbursedAmount: orderLoans.reduce((sum, loan) => sum + (Number(loan.disbursedAmount) || 0), 0),
    disbursedDate, disbursementMessageId: messageId, attachment: attachment.filename,
    updatedAt: new Date().toISOString()
  });
  return saved;
}

async function processRepaymentAttachment(messageId, attachment, token) {
  const workbook = await downloadAttachment(messageId, attachment, token);
  const rows = readSheetRows(workbook, 'Loan ID');
  let saved = 0;
  for (const [index, row] of rows.entries()) {
    const loanId = String(pick(row, ['Loan ID']) ?? '').trim().toUpperCase();
    if (!loanId || norm(loanId) === 'loanid') continue;
    const status = String(pick(row, ['Status', 'Transaction Status']) || 'SUCCESS').trim().toUpperCase();
    if (status && !['SUCCESS', 'PROCESSED', 'PAID', 'COMPLETED'].includes(status)) {
      console.info(`[LenDen sync] Ignoring non-success repayment row.`, { loanId, status, filename: attachment.filename });
      continue;
    }
    const creditDate = parseDate(pick(row, ['Credit Date', 'Repayment Date', 'Payment Date', 'Date']));
    const principal = parseMoney(pick(row, ['Principal Received (₹)', 'Principal Received (?)', 'Principal Received', 'Principal']));
    const total = parseMoney(pick(row, ['Total Received (₹)', 'Total Received (?)', 'Total Received', 'Total Amount Received']));
    const fee = parseMoney(pick(row, ['Platform Fee (₹)', 'Platform Fee (?)', 'Platform Fee', 'Fee']));
    if (!creditDate || (principal == null && total == null && fee == null)) {
      console.warn(`[LenDen sync] Skipping repayment row with missing date or payment values.`, { loanId, filename: attachment.filename, row });
      continue;
    }
    const event = {
      loanId, creditDate, principalReceived: principal ?? 0, totalReceived: total ?? principal ?? 0, platformFee: fee ?? 0,
      status: status || 'SUCCESS', sourceMessageId: messageId, sourceAttachment: attachment.filename, rowNumber: index + 2
    };
    event.id = [loanId, creditDate.y, creditDate.m + 1, creditDate.d, event.principalReceived, event.totalReceived, event.platformFee].join('|');
    await dbUpsert('repayments', event);
    const loan = await dbGet('loans', loanId);
    if (!loan) {
      console.warn(`[LenDen sync] Repayment saved, but its loan is not in the portfolio yet.`, { loanId, filename: attachment.filename });
      saved++;
      continue;
    }
    const events = await dbGetAllByIndex('repayments', 'loanId', loanId);
    const sorted = events.sort((a, b) => dateOrdinal(a.creditDate) - dateOrdinal(b.creditDate));
    const schedule = { ...(loan.inst || {}) };
    const start = loan.repaymentStartDate;
    if (loan.repaymentType === 'DAILY') {
      const monthlyActuals = {};
      for (const payment of sorted) {
        const installmentKey = dateKey(payment.creditDate);
        const total = monthlyActuals[installmentKey] || { pr: 0, pay: 0, fee: 0, paid: true, estimated: false };
        total.pr += payment.principalReceived;
        total.pay += payment.totalReceived;
        total.fee += payment.platformFee;
        total.bank = total.pay - total.fee;
        total.net = total.bank - total.pr;
        total.actualDate = payment.creditDate;
        monthlyActuals[installmentKey] = total;
      }
      Object.assign(schedule, monthlyActuals);
    } else if (start) {
      sorted.forEach((payment, paymentIndex) => {
        const installmentKey = dateKey(plusMonths(start, paymentIndex));
        const previous = schedule[installmentKey] || {};
        schedule[installmentKey] = {
          ...previous, pr: payment.principalReceived, pay: payment.totalReceived, fee: payment.platformFee,
          bank: payment.totalReceived - payment.platformFee, net: payment.totalReceived - payment.platformFee - payment.principalReceived,
          paid: true, actualDate: payment.creditDate, estimated: false
        };
      });
    }
    await dbUpsert('loans', {
      ...loan, inst: schedule, repayments: sorted, paidCount: Math.min(loan.tenure || sorted.length, sorted.length),
      updatedAt: new Date().toISOString(), repaymentReportMessageId: messageId
    });
    saved++;
  }
  console.log(`[LenDen sync] Saved ${saved} repayment rows from ${attachment.filename}`);
}

function dateOrdinal(date) { return Date.UTC(date.y, date.m, date.d) / 86400000; }

chrome.runtime.onInstalled.addListener(() => {
  chrome.storage.local.get(['hasCompletedFirstSync'], result => {
    if (!result.hasCompletedFirstSync) syncLenDenEmails('first').catch(error => console.error('[LenDen sync] Initial sync failed:', error));
  });
  chrome.alarms.create('dailyLenDenSync', { periodInMinutes: 1440 });
});

chrome.alarms.onAlarm.addListener(alarm => {
  if (alarm.name === 'dailyLenDenSync') syncLenDenEmails('daily').catch(error => console.error('[LenDen sync] Daily sync failed:', error));
});

chrome.runtime.onMessage.addListener((request, sender, sendResponse) => {
  if (request.action === 'triggerSync') {
    syncLenDenEmails(request.mode || 'daily', request.days || 2)
      .then(sendResponse)
      .catch(error => sendResponse({ success: false, error: error.message || String(error) }));
    return true;
  }
});
