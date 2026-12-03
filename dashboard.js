// dashboard.js - Handles file parsing, IndexedDB persistence, and matrix rendering

var ROWS = [], REPAY = [], MONTHS = [], LOANS = [], HEADER_ROW = 24, ESTIMATED = 0;
var MN = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
var KN = {2:1.010, 3:2.043, 4:3.16, 5:4.016, 6:5.115};
var TABLE_STATE = {w1: {column: null, direction: 'asc'}, w2: {column: null, direction: 'asc'}};

function fmt(x){ return x.toLocaleString("en-IN",{minimumFractionDigits:2,maximumFractionDigits:2}); }
function num(v){
  if (typeof v === "number") return Number.isFinite(v) ? v : 0;
  var n = parseFloat(String(v ?? "").replace(/[\u20B9,\s]/g, "").replace(/[^0-9.+-]/g, ""));
  return Number.isFinite(n) ? n : 0;
}
function key(y,m){ return y * 12 + m; }
function label(k){ return "1 " + MN[k % 12] + " " + Math.floor(k / 12); }
function normHeader(v){ return String(v ?? "").toLowerCase().replace(/[^a-z0-9]/g, ""); }

var FULL_MONTHS = ["january","february","march","april","may","june","july","august","september","october","november","december"];
function validDate(y, m, d) {
  if (!Number.isInteger(y) || !Number.isInteger(m) || !Number.isInteger(d)) return null;
  var dt = new Date(y, m, d);
  return dt.getFullYear() === y && dt.getMonth() === m && dt.getDate() === d ? {y: y, m: m, d: d} : null;
}
function expandYear(y) { return y < 100 ? 2000 + y : y; }
function monthIndex(token) {
  var t = String(token || "").toLowerCase().replace(/\.$/, "");
  for (var i = 0; i < MN.length; i++) { if (MN[i].toLowerCase() === t) return i; }
  if (t === "sept") return 8;
  return FULL_MONTHS.indexOf(t);
}

function parseFull(v) {
  if(v == null || v === "") return null;
  if(v instanceof Date) return Number.isNaN(v.getTime()) ? null : {y: v.getFullYear(), m: v.getMonth(), d: v.getDate()};
  if(typeof v === "number"){
    if(!Number.isFinite(v)) return null;
    var q = XLSX.SSF.parse_date_code(v);
    return q ? validDate(q.y, q.m - 1, q.d) : null;
  }
  var s = String(v).trim(), a, m;
  if(!s) return null;
  if(a = s.match(/^(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})(?:[T\s].*)?$/)) return validDate(+a[1], +a[2] - 1, +a[3]);
  if(a = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})(?:[\s,T].*)?$/)) {
    var yr = expandYear(+a[3]);
    return validDate(yr, +a[2] - 1, +a[1]) || validDate(yr, +a[1] - 1, +a[2]);
  }
  if(a = s.match(/^(\d{1,2})(?:st|nd|rd|th)?[\s,\/\-.]+([a-z]+\.?)[\s,\/\-.]+(\d{2,4})(?:[\s,T].*)?$/i)) {
    m = monthIndex(a[2]);
    if(m >= 0) return validDate(expandYear(+a[3]), m, +a[1]);
  }
  if(a = s.match(/^([a-z]+\.?)[\s,\/\-.]+(\d{1,2})(?:st|nd|rd|th)?[\s,\/\-.]+(\d{2,4})(?:[\s,T].*)?$/i)) {
    m = monthIndex(a[1]);
    if(m >= 0) return validDate(expandYear(+a[3]), m, +a[2]);
  }
  if(a = s.match(/^(\d{4})[\s,\/\-.]+([a-z]+\.?)[\s,\/\-.]+(\d{1,2})(?:st|nd|rd|th)?(?:[\s,T].*)?$/i)) {
    m = monthIndex(a[2]);
    if(m >= 0) return validDate(+a[1], m, +a[3]);
  }
  if(a = s.match(/^(\d{4})(\d{2})(\d{2})$/)) return validDate(+a[1], +a[2] - 1, +a[3]);
  if(!/^\d+$/.test(s)) {
    var parsed = new Date(s);
    if(!Number.isNaN(parsed.getTime())) return {y: parsed.getFullYear(), m: parsed.getMonth(), d: parsed.getDate()};
  }
  return null;
}
function dayNum(d){ return Date.UTC(d.y, d.m, d.d || 1) / 86400000; }
function pick(r, names){
  var entries = Object.entries(r || {}), map = new Map(entries.map(function(e){ return [normHeader(e[0]), e[1]]; }));
  for(var i = 0; i < names.length; i++){
    var v = map.get(normHeader(names[i]));
    if(v !== undefined && v !== null && v !== "") return v;
  }
  return null;
}

async function processAndStoreData() {
  LOANS = []; var set = {}; ESTIMATED = 0;
  var rep = {};
  
  REPAY.forEach(function(r){
    var st = String(pick(r, ["Status", "Transaction Status"]) || "SUCCESS").toUpperCase();
    if(st && !["SUCCESS", "PROCESSED", "PAID", "COMPLETED"].includes(st)) return;
    var pr = num(pick(r, ["Principal Received (?)", "Principal Received (₹)", "Principal Received", "Principal"]));
    var pay = num(pick(r, ["Total Received (?)", "Total Received (₹)", "Total Received", "Total Amount Received"]));
    var d = parseFull(pick(r, ["Credit Date", "Repayment Date", "Payment Date", "Date"]));
    var repaymentLoanId = String(pick(r, ["Loan ID"]) || "").trim().toUpperCase();
    if(!repaymentLoanId || (pr < 0.005 && pay < 0.005)) return;
    (rep[repaymentLoanId] = rep[repaymentLoanId] || []).push({pr: pr, pay: pay, fee: num(pick(r, ["Platform Fee (?)", "Platform Fee (₹)", "Platform Fee", "Fee"])), dn: d ? dayNum(d) : 0, dt: d});
  });
  Object.keys(rep).forEach(function(id){ rep[id].sort(function(a,b){ return a.dn - b.dn; }); });
  for(let r of ROWS) {
    var st = String(pick(r, ["Loan Status"]) || "").toUpperCase();
    var p = num(pick(r, ["Invested Amount (?)", "Disbursed Amount (?)", "Lent Amount (₹)", "Lent Amount"])),
        n = Math.round(num(pick(r, ["Tenure (in months)", "Tenure (months)", "Tenure (Months)"]))),
        rawRate = num(pick(r, ["Interest Rate (%p.a.)", "Interest Rate (%)", "Interest Rate"])),
        rate = rawRate > 0 && rawRate <= 1 ? rawRate : rawRate / 100,
        sdr = pick(r, ["Repayment Start Date", "Repayment Start Date (expected)"]), sd = parseFull(sdr), dd = parseFull(pick(r, ["Disbursement Date", "Disbursed Date"]));
    var typeRaw = String(pick(r, ["Repayment Type", "Loan Type"]) || "").trim().toLowerCase();
    var repaymentType = /daily/.test(typeRaw) ? "DAILY" : (/monthly|month/.test(typeRaw) ? "MONTHLY" : "");
    if(!p || !n || !rawRate) continue;
    
    var loanId = String(pick(r, ["Loan ID"]) || "").trim().toUpperCase();
    var existing = await dbGet("loans", loanId);
    if(!repaymentType && existing?.repaymentType) repaymentType = existing.repaymentType;
    if(!sd && existing?.repaymentStartDate) sd = existing.repaymentStartDate;
    if(!dd && existing?.disbursedDate) dd = existing.disbursedDate;
    if(!sd && dd) {
      var startMonth = new Date(dd.y, dd.m + (dd.d <= 20 ? 1 : 2), 1);
      sd = {y: startMonth.getFullYear(), m: startMonth.getMonth(), d: 1};
    }
    if(!sd) continue;
    var list = rep[loanId] || [];
    var recvPr = num(pick(r, ["Principal Received (₹)", "Principal Received (?)", "Principal Received"])),
        recvTot = num(pick(r, ["Total Received (₹)", "Total Received (?)", "Total Amount Received (₹)", "Total Received"])),
        recvFee = num(pick(r, ["Platform Fee (₹)", "Platform Fee (?)", "Platform Fee"]));
    var lPr = 0, lPay = 0, lFee = 0; list.forEach(function(x){ lPr += x.pr; lPay += x.pay; lFee += x.fee; });
    if(lPr > recvPr){ recvPr = lPr; recvTot = Math.max(recvTot, lPay); recvFee = Math.max(recvFee, lFee); }
    var paid = Math.min(n, Math.max(list.length, Math.round(recvPr / (p / n))));
    var outst = pick(r, ["Principal Outstanding (₹)", "Principal Outstanding (?)"]); outst = (outst === null || isNaN(parseFloat(outst))) ? (p - recvPr) : Math.min(parseFloat(outst), p - recvPr + 0.01);
    var tot = num(pick(r, ["Total Repayment Amount (illustrative) (₹)", "Total Repayment Amount (illustrative) (?)"]));
    if(!tot){ var stub = (dd && sd)? Math.max(0, dayNum({y: sd.y, m: sd.m, d: sd.d}) - dayNum(dd)) : 0; tot = p * (1 + rate * (stub / 365 + (KN[n] || (n - 1)) / 12)); ESTIMATED++; }
    
    var inst = {}, k0 = key(sd.y, sd.m);
    var un = paid - list.length, lp = Math.max(0, recvPr - lPr) / Math.max(un, 1), ly = Math.max(0, recvTot - lPay) / Math.max(un, 1), lf = Math.max(0, recvFee - lFee) / Math.max(un, 1);
    for(var i = 0; i < paid; i++){
      var x = i < list.length? list[i] : {pr: lp, pay: ly, fee: lf, dt: null};
      var cellMonth = x.dt ? key(x.dt.y, x.dt.m) : (k0 + i);
      set[cellMonth] = 1;
      inst[cellMonth] = {pr: x.pr, pay: x.pay, fee: x.fee, bank: x.pay - x.fee, net: x.pay - x.fee - x.pr, paid: true, estimated: !x.dt, dt: x.dt};
    }
    var rem = n - paid;
    if(rem > 0 && outst > 0.005){
      var apr = outst / rem, apay = Math.max(outst, tot - recvTot) / rem, afee = apr * (n > 3? 0.03 : 0.01);
      for(var j = 0; j < rem; j++){
        var remMonth = k0 + paid + j;
        if(!inst[remMonth]){ set[remMonth] = 1; inst[remMonth] = {pr: apr, pay: apay, fee: afee, bank: apay - afee, net: apay - afee - apr, paid: false, estimated: true}; }
      }
    }
    
    var priorActuals = {};
    Object.keys(existing?.inst || {}).forEach(function(k){
      var cell = existing.inst[k];
      if(cell && cell.paid && !cell.estimated) priorActuals[k] = cell;
    });
    var loanObj = {
      ...(existing || {}), loanId: loanId, amountLent: p, disbursedAmount: p, tenure: n,
      interestRate: rate * 100, repaymentType: repaymentType || existing?.repaymentType || "",
      disbursedDate: dd || existing?.disbursedDate,
      repaymentStartDate: sd || existing?.repaymentStartDate, status: st || existing?.status,
      paidCount: Math.max(paid, existing?.paidCount || 0),
      receivedPrincipal: existing?.receivedPrincipal != null ? Math.max(recvPr, num(existing.receivedPrincipal)) : recvPr,
      receivedInterest: existing?.receivedInterest != null ? Math.max(Math.max(0, recvTot - recvPr), num(existing.receivedInterest)) : Math.max(0, recvTot - recvPr),
      receivedTotal: existing?.receivedTotal != null ? Math.max(recvTot, num(existing.receivedTotal)) : recvTot,
      receivedFees: existing?.receivedFees != null ? Math.max(recvFee, num(existing.receivedFees)) : recvFee,
      inst: Object.assign({}, existing?.inst || {}, inst, priorActuals)
    };
    LOANS.push(loanObj);
    
    // Save to IndexedDB asynchronously
    await dbUpsert("loans", loanObj);
  }
  
  MONTHS = Object.keys(set).map(Number).sort(function(a,b){ return a - b; });
  await applyStoredRepayments();
  await reloadDashboardFromDB();
  return LOANS.length;
}

// Replace renderMatrix and sorting bindings in dashboard.js with this:

function getSortedLoans(sortMode) {
  var loansCopy = [...LOANS];
  if (sortMode !== "file") {
    loansCopy.sort(function(a, b) {
      if (!a.disbursedDate) return 1;
      if (!b.disbursedDate) return -1;
      var x = dayNum(a.disbursedDate), y = dayNum(b.disbursedDate);
      return sortMode === "desc" ? y - x : x - y;
    });
  }
  return loansCopy;
}

function sortableHeader(text, column, extraClass) {
  return '<th data-sort-column="' + column + '"' + (extraClass ? ' class="' + extraClass + '"' : '') + '>' + text + '</th>';
}

function cellComparable(cell) {
  var text = String(cell ? cell.textContent : '').trim();
  if (!text || text === '-' || text === '—') return null;
  var dateMatch = text.match(/^(\d{1,2})\s+([a-z]{3})\s+(\d{4})$/i);
  if (dateMatch) {
    var month = MN.map(function(name){ return name.toLowerCase(); }).indexOf(dateMatch[2].toLowerCase());
    if (month >= 0) return {type: 'number', value: Date.UTC(+dateMatch[3], month, +dateMatch[1])};
  }
  var numeric = Number(text.replace(/[^0-9.+-]/g, ''));
  if (Number.isFinite(numeric) && /[0-9]/.test(text)) return {type: 'number', value: numeric};
  return {type: 'text', value: text.toLocaleLowerCase()};
}

function setupTableTools(tableId) {
  var suffix = tableId.toUpperCase();
  var select = document.getElementById('filterColumn' + suffix);
  var table = document.querySelector('#' + tableId + ' table');
  if (!table) {
    if (select) select.innerHTML = '<option value="">Choose a column…</option>';
    return;
  }
  var oldValue = select.value;
  var headers = Array.from(table.querySelectorAll('thead th[data-sort-column]'));
  select.innerHTML = '<option value="">Choose a column…</option>' + headers.map(function(header){
    return '<option value="' + header.dataset.sortColumn + '">' + header.textContent.replace(/[↕↑↓]/g, '').trim() + '</option>';
  }).join('');
  if (headers.some(function(header){ return header.dataset.sortColumn === oldValue; })) select.value = oldValue;
  applyTableState(tableId);
}

function applyTableState(tableId) {
  var table = document.querySelector('#' + tableId + ' table');
  if (!table) return;
  var suffix = tableId.toUpperCase(), state = TABLE_STATE[tableId];
  var selectedColumn = document.getElementById('filterColumn' + suffix).value;
  var query = document.getElementById('filterText' + suffix).value.trim().toLocaleLowerCase();
  var rows = Array.from(table.querySelectorAll('tbody tr:not(.tot)'));
  if (state.column !== null) {
    rows.sort(function(a, b){
      var av = cellComparable(a.cells[state.column]), bv = cellComparable(b.cells[state.column]);
      if (!av && !bv) return 0;
      if (!av) return 1;
      if (!bv) return -1;
      var compared = av.type === 'number' && bv.type === 'number'
        ? av.value - bv.value
        : String(av.value).localeCompare(String(bv.value), undefined, {numeric: true});
      return state.direction === 'asc' ? compared : -compared;
    });
    var body = table.querySelector('tbody');
    rows.forEach(function(row){ body.appendChild(row); });
  }
  rows.forEach(function(row){
    var cell = selectedColumn === '' ? null : row.cells[Number(selectedColumn)];
    row.hidden = !!query && (!cell || !cell.textContent.toLocaleLowerCase().includes(query));
  });
  table.querySelectorAll('thead th[data-sort-column]').forEach(function(header){
    header.classList.remove('sort-asc', 'sort-desc');
    if (state.column !== null && Number(header.dataset.sortColumn) === state.column) header.classList.add(state.direction === 'asc' ? 'sort-asc' : 'sort-desc');
    header.setAttribute('aria-sort', state.column !== null && Number(header.dataset.sortColumn) === state.column ? (state.direction === 'asc' ? 'ascending' : 'descending') : 'none');
  });
}

function bindTableTools(tableId) {
  var suffix = tableId.toUpperCase();
  document.getElementById('filterColumn' + suffix).addEventListener('change', function(){ applyTableState(tableId); });
  document.getElementById('filterText' + suffix).addEventListener('input', function(){ applyTableState(tableId); });
  document.getElementById('clearFilter' + suffix).addEventListener('click', function(){
    document.getElementById('filterColumn' + suffix).value = '';
    document.getElementById('filterText' + suffix).value = '';
    applyTableState(tableId);
  });
  document.getElementById(tableId).addEventListener('click', function(event){
    var header = event.target.closest('th[data-sort-column]');
    if (!header) return;
    var state = TABLE_STATE[tableId], column = Number(header.dataset.sortColumn);
    state.direction = state.column === column && state.direction === 'asc' ? 'desc' : 'asc';
    state.column = column;
    applyTableState(tableId);
  });
}

function renderMatrix(){
  updateSummaryCards();
  renderTable1();
  renderTable2();
}

function updateSummaryCards(){
  var invested = 0, principalReceived = 0, interestReceived = 0;
  LOANS.forEach(function(loan){
    invested += num(loan.amountLent);
    var actualCells = Object.values(loan.inst || {}).filter(function(cell){ return cell && cell.paid && !cell.estimated; });
    principalReceived += loan.receivedPrincipal == null
      ? actualCells.reduce(function(sum,cell){ return sum + num(cell.pr); }, 0)
      : num(loan.receivedPrincipal);
    interestReceived += loan.receivedInterest == null
      ? actualCells.reduce(function(sum,cell){ return sum + (cell.int == null ? num(cell.pay) - num(cell.pr) : num(cell.int)); }, 0)
      : num(loan.receivedInterest);
  });
  var summaries = [
    ['Loans tracked', LOANS.length.toLocaleString('en-IN'), 'Stored in this portfolio'],
    ['Total invested', '₹' + fmt(invested), 'Across stored loans'],
    ['Principal received', '₹' + fmt(principalReceived), 'From recorded repayments'],
    ['Interest received', '₹' + fmt(interestReceived), 'Before platform fees']
  ];
  document.getElementById('cards').innerHTML = summaries.map(function(item){
    return '<article class="metric"><span>' + item[0] + '</span><strong>' + item[1] + '</strong><small>' + item[2] + '</small></article>';
  }).join('');
}

function loanReceivedPrincipal(loan){
  if (loan && loan.receivedPrincipal != null) return num(loan.receivedPrincipal);
  return Object.values((loan && loan.inst) || {}).reduce(function(sum, cell){
    return sum + (cell && cell.paid && !cell.estimated ? num(cell.pr) : 0);
  }, 0);
}

function isLoanClosed(loan){
  var lent = num(loan && loan.amountLent);
  return lent > 0 && loanReceivedPrincipal(loan) >= lent - 1;
}

function getMonthsForLoans(loans){
  var monthSet = {};
  loans.forEach(function(loan){
    Object.keys(loan.inst || {}).forEach(function(month){ monthSet[month] = true; });
  });
  return Object.keys(monthSet).map(Number).sort(function(a, b){ return a - b; });
}

function renderTable1(){
  var w1 = document.getElementById("w1");
  if (!LOANS.length) { w1.innerHTML = ""; setupTableTools('w1'); return; }
  var sortMode = document.getElementById("sortW1") ? document.getElementById("sortW1").value : "asc";
  var openLoans = getSortedLoans(sortMode).filter(function(l){ return !isLoanClosed(l); });
  if (!openLoans.length) {
    w1.innerHTML = '<p class="mut" style="padding:14px 16px;margin:0;">No open loans found. All tracked loans have received their full principal.</p>';
    setupTableTools('w1');
    return;
  }
  var tableMonths = getMonthsForLoans(openLoans);
  var all = {};
  tableMonths.forEach(function(k){ all[k] = {pr: 0}; });
  openLoans.forEach(function(l){ tableMonths.forEach(function(k){ var c = l.inst[k]; if(!c) return; all[k].pr += num(c.pr); }); });
  var inv = openLoans.reduce(function(a,l){ return a + num(l.amountLent); }, 0);

  var today = new Date();
  var currentMonthKey = key(today.getFullYear(), today.getMonth());

  var h = '<table><thead><tr>' + sortableHeader('Loan ID', 0, 'l') + sortableHeader('Tenure', 1) + sortableHeader('Interest rate', 2) + sortableHeader('Repayment type', 3) + sortableHeader('Invested', 4) + sortableHeader('Disbursed on', 5);
  tableMonths.forEach(function(k, index){ h += sortableHeader(label(k), 6 + index); });
  h += '</tr></thead><tbody><tr class="tot"><td class="l">TOTAL (open: ' + openLoans.length + ')</td><td></td><td></td><td></td><td>' + fmt(inv) + '</td><td></td>';
  tableMonths.forEach(function(k){ h += "<td>" + fmt(all[k].pr) + "</td>"; });
  h += "</tr>";
  openLoans.forEach(function(l){
    var startKey = l.repaymentStartDate ? key(l.repaymentStartDate.y, l.repaymentStartDate.m) : null;
    h += '<tr><td class="l">' + l.loanId + '</td><td>' + l.tenure + '</td><td>' + (Number.isFinite(Number(l.interestRate)) ? fmt(Number(l.interestRate)) + "%" : "—") + '</td><td>' + (l.repaymentType || "") + '</td><td>' + fmt(l.amountLent) + '</td><td>' + (l.disbursedDate ? l.disbursedDate.d + " " + MN[l.disbursedDate.m] + " " + l.disbursedDate.y : "") + '</td>';
    tableMonths.forEach(function(k){
      var x = l.inst[k];
      if (!x) { h += '<td class="mut">–</td>'; return; }
      var paidDt = x.dt || x.actualDate;
      var prVal = num(x.pr);
      var isPreStartInterestOnly = !!(x.paid && prVal < 0.005 && startKey != null && k < startKey);
      var hasPaidPrincipal = !!(x.paid && prVal >= 0.005);
      var paidByMonthEnd = hasPaidPrincipal && (!paidDt || key(paidDt.y, paidDt.m) <= k);
      var paidLate = hasPaidPrincipal && paidDt && key(paidDt.y, paidDt.m) > k;
      var isOverdue = !isPreStartInterestOnly && (paidLate || (!hasPaidPrincipal && k < currentMonthKey));
      if (paidByMonthEnd) {
        h += '<td class="cell-paid">✓ ' + fmt(prVal) + '</td>';
      } else if (isOverdue) {
        h += '<td class="cell-overdue">' + (x.paid ? '✓ ' : '') + fmt(prVal) + '</td>';
      } else {
        h += '<td>' + (x.paid ? '✓ ' : '') + fmt(prVal) + '</td>';
      }
    });
    h += "</tr>";
  });
  w1.innerHTML = h + "</tbody></table>";
  setupTableTools('w1');
}

function renderTable2(){
  var w2 = document.getElementById("w2");
  if (!LOANS.length) { w2.innerHTML = ""; setupTableTools('w2'); return; }
  var sortMode = document.getElementById("sortW2") ? document.getElementById("sortW2").value : "asc";
  var closedLoans = getSortedLoans(sortMode).filter(isLoanClosed);
  if (!closedLoans.length) {
    w2.innerHTML = '<p class="mut" style="padding:14px 16px;margin:0;">No closed loans yet. Loans appear here once their full principal is received.</p>';
    setupTableTools('w2');
    return;
  }
  var tableMonths = getMonthsForLoans(closedLoans);
  var all = {}, F = ["pay","fee","bank","pr","int","net"];
  tableMonths.forEach(function(k){ all[k] = {}; F.forEach(function(f){ all[k][f] = 0; }); });
  closedLoans.forEach(function(l){ tableMonths.forEach(function(k){ var c = l.inst[k]; if(!c) return;
    F.forEach(function(f){ all[k][f] += f === "int" ? (c.int == null ? num(c.pay) - num(c.pr) : num(c.int)) : num(c[f]); });
  }); });
  var inv = closedLoans.reduce(function(a,l){ return a + num(l.amountLent); }, 0);
  var sub = ["In bank","Platform fee","Principal","Interest received","Net profit"], fl = ["bank","fee","pr","int","net"];

  var h = '<table><thead><tr><th data-sort-column="0" class="l" rowspan="2">Loan ID</th><th data-sort-column="1" rowspan="2">Tenure</th><th data-sort-column="2" rowspan="2">Interest rate</th><th data-sort-column="3" rowspan="2">Repayment type</th><th data-sort-column="4" rowspan="2">Invested</th><th data-sort-column="5" rowspan="2">Disbursed on</th>';
  tableMonths.forEach(function(k){ h += '<th colspan="5">' + label(k) + "</th>"; });
  h += '</tr><tr class="h2">';
  tableMonths.forEach(function(k, monthIndex){ sub.forEach(function(s, subIndex){ h += sortableHeader(label(k) + ' ' + s, 6 + monthIndex * sub.length + subIndex); }); });
  h += '</tr></thead><tbody><tr class="tot"><td class="l">TOTAL (closed: ' + closedLoans.length + ')</td><td></td><td></td><td></td><td>' + fmt(inv) + "</td><td></td>";
  tableMonths.forEach(function(k){ fl.forEach(function(f){ h += "<td>" + fmt(all[k][f]) + "</td>"; }); });
  h += "</tr>";
  closedLoans.forEach(function(l){
    h += '<tr><td class="l">' + l.loanId + '</td><td>' + l.tenure + '</td><td>' + (Number.isFinite(Number(l.interestRate)) ? fmt(Number(l.interestRate)) + "%" : "—") + '</td><td>' + (l.repaymentType || "") + '</td><td>' + fmt(l.amountLent) + '</td><td>' + (l.disbursedDate ? l.disbursedDate.d + " " + MN[l.disbursedDate.m] + " " + l.disbursedDate.y : "") + '</td>';
    tableMonths.forEach(function(k){ var x = l.inst[k]; fl.forEach(function(f){ if(!x){ h += '<td class="mut">-</td>'; return; } var value = f === "int" ? (x.int == null ? num(x.pay) - num(x.pr) : num(x.int)) : num(x[f]); h += '<td' + (x.paid ? ' class="ok"' : '') + '>' + fmt(value) + '</td>'; }); });
    h += "</tr>";
  });
  w2.innerHTML = h + "</tbody></table>";
  setupTableTools('w2');
}

function readFile(file) {
  return new Promise(function(resolve, reject) {
    var reader = new FileReader();
    reader.onerror = function(){ reject(reader.error || new Error('Could not read the selected file.')); };
    reader.onload = function(event) {
      try {
        var workbook = XLSX.read(event.target.result, {type: 'array', cellDates: true});
        var rows = null;
        for (var i = 0; i < workbook.SheetNames.length && !rows; i++) {
          var matrix = XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[i]], {header: 1, defval: null, raw: true});
          var headerIndex = matrix.findIndex(function(row){ return row && row.some(function(cell){ return normHeader(cell) === 'loanid'; }); });
          if (headerIndex < 0) continue;
          var headers = matrix[headerIndex].map(function(cell){ return String(cell ?? '').replace(/\s+/g, ' ').trim(); });
          rows = matrix.slice(headerIndex + 1).filter(function(row){ return row && row.some(function(cell){ return cell !== null && cell !== ''; }); }).map(function(row){
            var item = {};
            headers.forEach(function(header, column){ if(header) item[header] = row[column] === undefined ? null : row[column]; });
            return item;
          }).filter(function(item){ return pick(item, ['Loan ID']); });
        }
        if (!rows) throw new Error('No header row containing Loan ID was found.');
        if (!rows.length) throw new Error('The report has a Loan ID header but no loan rows.');
        resolve(rows);
      } catch (error) { reject(error); }
    };
    reader.readAsArrayBuffer(file);
  });
}

function reportStatus(id, message, isError) {
  var node = document.getElementById(id);
  node.textContent = message;
  node.style.color = isError ? '#b42318' : '';
}

document.getElementById('fInvestment').addEventListener('change', function(event){
  var file = event.target.files[0];
  reportStatus('investmentStatus', file ? 'Selected. Click Submit investment report to import it.' : '', false);
});
document.getElementById('btnInvestmentSubmit').addEventListener('click', async function(){
  var file = document.getElementById('fInvestment').files[0];
  if (!file) { reportStatus('investmentStatus', 'Choose an investment report first.', true); return; }
  var button = this;
  button.disabled = true;
  reportStatus('investmentStatus', 'Reading and saving investment report…', false);
  try {
    ROWS = await readFile(file);
    REPAY = [];
    await processAndStoreData();
    reportStatus('investmentStatus', 'Processed ' + ROWS.length + ' investment rows. Matrix refreshed from IndexedDB.', false);
  } catch (error) {
    reportStatus('investmentStatus', 'Import failed: ' + (error.message || error), true);
  } finally { button.disabled = false; }
});

document.getElementById('fRepayment').addEventListener('change', function(event){
  var file = event.target.files[0];
  reportStatus('repaymentStatus', file ? 'Selected. Click Submit repayment report to import it.' : '', false);
});
document.getElementById('btnRepaymentSubmit').addEventListener('click', async function(){
  var file = document.getElementById('fRepayment').files[0];
  if (!file) { reportStatus('repaymentStatus', 'Choose a repayment report first.', true); return; }
  var button = this;
  button.disabled = true;
  reportStatus('repaymentStatus', 'Reading repayments and updating IndexedDB…', false);
  try {
    var rows = await readFile(file);
    var result = await importRepaymentRows(rows, file.name);
    await reloadDashboardFromDB();
    reportStatus('repaymentStatus', 'Imported ' + result.saved + ' repayment rows; updated ' + result.updated + ' loans; ' + result.unmatched + ' rows had no matching investment loan. Matrix refreshed.', result.unmatched > 0);
  } catch (error) {
    reportStatus('repaymentStatus', 'Import failed: ' + (error.message || error), true);
  } finally { button.disabled = false; }
});

async function resolveRepaymentEventId(baseId, transactionId) {
  if (!transactionId) return baseId;
  var existing = await dbGet('repayments', baseId);
  if (!existing || !existing.transactionId || existing.transactionId === transactionId) return baseId;
  return baseId + '|' + transactionId;
}

async function importRepaymentRows(rows, filename) {
  var saved = 0;
  for (var i = 0; i < rows.length; i++) {
    var row = rows[i];
    var loanId = String(pick(row, ['Loan ID']) || '').trim().toUpperCase();
    if (!loanId) continue;
    var status = String(pick(row, ['Status', 'Transaction Status']) || 'SUCCESS').trim().toUpperCase();
    if (status && !['SUCCESS', 'PROCESSED', 'PAID', 'COMPLETED'].includes(status)) continue;
    var date = parseFull(pick(row, ['Credit Date', 'Repayment Date', 'Payment Date', 'Date']));
    var principalRaw = pick(row, ['Principal Received (?)', 'Principal Received (₹)', 'Principal Received', 'Principal']);
    var totalRaw = pick(row, ['Total Received (?)', 'Total Received (₹)', 'Total Received', 'Total Amount Received (?)']);
    var interestRaw = pick(row, ['Interest Received (?)', 'Interest Received (₹)', 'Interest Received', 'Interest']);
    var fee = num(pick(row, ['Platform Fee (?)', 'Platform Fee (₹)', 'Platform Fee', 'Fee']));
    var principal = principalRaw == null || principalRaw === '' ? null : num(principalRaw);
    var total = totalRaw == null || totalRaw === '' ? null : num(totalRaw);
    var interest = interestRaw == null || interestRaw === '' ? null : num(interestRaw);
    if (total == null && principal != null && interest != null) total = principal + interest;
    if (interest == null && total != null && principal != null) interest = total - principal;
    if (!date || (principal == null && total == null && interest == null)) {
      console.warn('[Report import] Skipped repayment row missing date or payment values.', {loanId: loanId, filename: filename, row: row});
      continue;
    }
    principal = principal == null ? 0 : principal;
    total = total == null ? principal + (interest || 0) : total;
    interest = interest == null ? total - principal : interest;
    var transactionId = String(pick(row, ['Transaction ID / UTR', 'Transaction ID', 'UTR']) || '').trim() || null;
    var baseId = [loanId, date.y, date.m + 1, date.d, principal, total, fee].join('|');
    var id = await resolveRepaymentEventId(baseId, transactionId);
    await dbUpsert('repayments', {
      id: id, loanId: loanId, creditDate: date, principalReceived: principal,
      interestReceived: interest, totalReceived: total, platformFee: fee,
      transactionId: transactionId, status: status || 'SUCCESS',
      source: 'uploaded_repayment_report', sourceFile: filename
    });
    saved++;
  }
  var updated = await applyStoredRepayments();
  var loans = await dbGetAll('loans');
  var loanIds = new Set(loans.map(function(loan){ return String(loan.loanId).toUpperCase(); }));
  var events = await dbGetAll('repayments');
  var unmatched = new Set(events.filter(function(event){ return event.sourceFile === filename && !loanIds.has(String(event.loanId).toUpperCase()); }).map(function(event){ return event.id; })).size;
  return {saved: saved, updated: updated, unmatched: unmatched};
}

function buildMonthlyProjectionForLoan(loan) {
  var p = num(loan && loan.amountLent), n = Math.round(num(loan && loan.tenure)), sd = loan && loan.repaymentStartDate;
  if (!p || !n || !sd) return {};
  var rawRate = num(loan && loan.interestRate);
  var rate = rawRate > 0 && rawRate <= 1 ? rawRate : rawRate / 100;
  var dd = loan && loan.disbursedDate;
  var stub = dd ? Math.max(0, dayNum({y: sd.y, m: sd.m, d: sd.d || 1}) - dayNum(dd)) : 0;
  var total = p * (1 + rate * (stub / 365 + (KN[n] || (n - 1)) / 12));
  var principal = p / n, installment = total / n, fee = principal * (n > 3 ? 0.03 : 0.01);
  var k0 = key(sd.y, sd.m), schedule = {};
  for (var i = 0; i < n; i++) {
    schedule[k0 + i] = {pr: principal, pay: installment, int: installment - principal, fee: fee, bank: installment - fee, net: installment - fee - principal, paid: false, estimated: true};
  }
  return schedule;
}

async function applyStoredRepayments() {
  var events = await dbGetAll('repayments');
  var loans = await dbGetAll('loans');
  var updated = 0;
  for (var loan of loans) {
    var loanEvents = events.filter(function(event){ return String(event.loanId).toUpperCase() === String(loan.loanId).toUpperCase(); });
    if (!loanEvents.length) continue;
    loanEvents.sort(function(a,b){ return dayNum(a.creditDate) - dayNum(b.creditDate); });
    var byMonth = {};
    loanEvents.forEach(function(payment){
      var month = key(payment.creditDate.y, payment.creditDate.m);
      var cell = byMonth[month] || {pr: 0, pay: 0, int: 0, fee: 0, paid: true, estimated: false};
      cell.pr += num(payment.principalReceived);
      cell.pay += num(payment.totalReceived);
      cell.int += payment.interestReceived == null ? num(payment.totalReceived) - num(payment.principalReceived) : num(payment.interestReceived);
      cell.fee += num(payment.platformFee);
      cell.bank = cell.pay - cell.fee;
      cell.net = cell.bank - cell.pr;
      cell.dt = payment.creditDate;
      cell.actualDate = payment.creditDate;
      byMonth[month] = cell;
    });
    var isDaily = String(loan.repaymentType || '').toUpperCase() === 'DAILY';
    var baseProjection = (!isDaily && loan.amountLent && loan.tenure && loan.repaymentStartDate)
      ? buildMonthlyProjectionForLoan(loan)
      : Object.fromEntries(Object.entries(loan.inst || {}).filter(function(entry){ return entry[1] && (!entry[1].paid || entry[1].estimated); }));
    var inst = Object.assign({}, baseProjection, byMonth);
    await dbUpsert('loans', {
      ...loan, inst: inst, paidCount: Object.keys(byMonth).length,
      receivedPrincipal: loanEvents.reduce(function(sum,event){ return sum + num(event.principalReceived); }, 0),
      receivedInterest: loanEvents.reduce(function(sum,event){ return sum + (event.interestReceived == null ? num(event.totalReceived) - num(event.principalReceived) : num(event.interestReceived)); }, 0),
      receivedTotal: loanEvents.reduce(function(sum,event){ return sum + num(event.totalReceived); }, 0),
      receivedFees: loanEvents.reduce(function(sum,event){ return sum + num(event.platformFee); }, 0), updatedAt: new Date().toISOString()
    });
    updated++;
  }
  return updated;
}
// Helper to fetch all records from an IndexedDB store
function getAllFromStore(db, storeName) {
    return new Promise((resolve, reject) => {
        const transaction = db.transaction(storeName, "readonly");
        const store = transaction.objectStore(storeName);
        const request = store.getAll();
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
    });
}

async function reloadDashboardFromDB() {
  const db = await openDB();
  LOANS = await getAllFromStore(db, "loans");
  var monthSet = {};
  LOANS.forEach(function(loan){
    Object.keys(loan.inst || {}).forEach(function(month){ monthSet[month] = true; });
  });
  MONTHS = Object.keys(monthSet).map(Number).sort(function(a,b){ return a - b; });
  var message = document.getElementById("msg");
  if (!LOANS.length) {
    message.style.display = "";
    message.textContent = "No loans are stored yet. Import an investment report or sync disbursement emails.";
    updateSummaryCards();
    document.getElementById("w1").innerHTML = "";
    document.getElementById("w2").innerHTML = "";
    setupTableTools('w1');
    setupTableTools('w2');
    return LOANS;
  }
  message.style.display = "none";
  renderMatrix();
  return LOANS;
}

// Load existing stored data on startup and render matrix
document.addEventListener("DOMContentLoaded", async () => {
    try {
        await applyStoredRepayments();
        await reloadDashboardFromDB();
    } catch (err) {
        console.error("Error loading data from IndexedDB on startup:", err);
    }

    // Manual Gmail Sync UI Handlers
    const syncModeEl = document.getElementById("syncMode");
    const btnSyncEl = document.getElementById("btnSync");

    if (syncModeEl) {
        syncModeEl.addEventListener("change", (e) => {
            document.getElementById("customDaysWrapper").style.display =
                e.target.value === "custom" ? "inline-flex" : "none";
        });
    }

    if (btnSyncEl) {
        btnSyncEl.addEventListener("click", () => {
            const mode = document.getElementById("syncMode").value;
            const days = parseInt(document.getElementById("customDays").value) || 2;
            const statusEl = document.getElementById("syncStatus");
            statusEl.textContent = "Syncing with Gmail...";

            chrome.runtime.sendMessage(
                { action: "triggerSync", mode: mode === "custom" ? "manual" : mode, days: days },
                (res) => {
                    if (res && res.success) {
                        statusEl.textContent = `Sync complete: ${res.count} emails, ${res.recognized || 0} recognized, ${res.failed || 0} errors. See extension logs for skipped mail.`;
                        setTimeout(() => location.reload(), 1500);
                    } else {
                        statusEl.textContent = "Sync failed: " + (res?.error || "Unknown error");
                    }
                }
            );
        });
    }

    // ---> PUT THEM RIGHT HERE AT THE BOTTOM OF DOMContentLoaded <---
    const sortW1El = document.getElementById("sortW1");
    if (sortW1El) {
        sortW1El.addEventListener("change", renderTable1);
    }

    const sortW2El = document.getElementById("sortW2");
    if (sortW2El) {
        sortW2El.addEventListener("change", renderTable2);
    }

    bindTableTools('w1');
    bindTableTools('w2');
});
