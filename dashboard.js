// dashboard.js - Handles file parsing, IndexedDB persistence, and matrix rendering

var ROWS = [], REPAY = [], MONTHS = [], LOANS = [], HEADER_ROW = 24, ESTIMATED = 0;
var MN = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
var KN = {2:1.010, 3:2.043, 4:3.16, 5:4.016, 6:5.115};

function fmt(x){ return x.toLocaleString("en-IN",{minimumFractionDigits:2,maximumFractionDigits:2}); }
function num(v){ var n = parseFloat(v); return isNaN(n)? 0 : n; }
function key(y,m){ return y * 12 + m; }
function label(k){ return "1 " + MN[k % 12] + " " + Math.floor(k / 12); }

function parseFull(v) {
  if(v == null || v === "") return null;
  if(v instanceof Date) return {y: v.getFullYear(), m: v.getMonth(), d: v.getDate()};
  if(typeof v === "number"){ var q = XLSX.SSF.parse_date_code(v); return q? {y: q.y, m: q.m - 1, d: q.d} : null; }
  var s = String(v).trim(), a;
  if(a = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/)) return {y: +a[3], m: +a[2] - 1, d: +a[1]};
  if(a = s.match(/^(\d{4})-(\d{2})-(\d{2})/)) return {y: +a[1], m: +a[2] - 1, d: +a[3]};
  return null;
}
function dayNum(d){ return Date.UTC(d.y, d.m, d.d || 1) / 86400000; }
function pick(r, names){ for(var i = 0; i < names.length; i++){ var v = r[names[i]]; if(v !== undefined && v !== null && v !== "") return v; } return null; }

async function processAndStoreData() {
  LOANS = []; var set = {}; ESTIMATED = 0;
  var rep = {};
  
  REPAY.forEach(function(r){
    var st = String(pick(r, ["Status"]) || "").toUpperCase();
    if(st && st !== "SUCCESS") return;
    var pr = num(pick(r, ["Principal Received (₹)"])); if(pr < 0.005) return;
    var d = parseFull(pick(r, ["Credit Date"]));
    (rep[r["Loan ID"]] = rep[r["Loan ID"]] || []).push({pr: pr, pay: num(pick(r, ["Total Received (₹)"])), fee: num(pick(r, ["Platform Fee (₹)"])), dn: d? dayNum(d) : 0, dt: d});
  });
  for(var id in rep) rep[id].sort(function(a,b){ return a.dn - b.dn; });

  for(let r of ROWS) {
    var st = String(pick(r, ["Loan Status"]) || "").toUpperCase();
    if(STSEL[st] === false) continue;
    var p = num(pick(r, ["Invested Amount (₹)", "Disbursed Amount (₹)"])),
        n = Math.round(num(pick(r, ["Tenure (in months)", "Tenure (months)"]))),
        rate = num(pick(r, ["Interest Rate (%p.a.)", "Interest Rate (%)"])) / 100,
        sdr = pick(r, ["Repayment Start Date", "Repayment Start Date (expected)"]), sd = parseFull(sdr), dd = parseFull(pick(r, ["Disbursement Date"]));
    if(!p || !n || !sd) continue;
    
    var loanId = r["Loan ID"];
    var list = rep[loanId] || [];
    var recvPr = num(pick(r, ["Principal Received (₹)"])), recvTot = num(pick(r, ["Total Received (₹)", "Total Amount Received (₹)"])), recvFee = num(pick(r, ["Platform Fee (₹)"]));
    var lPr = 0, lPay = 0, lFee = 0; list.forEach(function(x){ lPr += x.pr; lPay += x.pay; lFee += x.fee; });
    if(lPr > recvPr){ recvPr = lPr; recvTot = Math.max(recvTot, lPay); recvFee = Math.max(recvFee, lFee); }
    var paid = Math.min(n, Math.max(list.length, Math.round(recvPr / (p / n))));
    var outst = pick(r, ["Principal Outstanding (₹)"]); outst = (outst === null || isNaN(parseFloat(outst))) ? (p - recvPr) : Math.min(parseFloat(outst), p - recvPr + 0.01);
    var tot = num(pick(r, ["Total Repayment Amount (illustrative) (₹)"]));
    if(!tot){ var stub = (dd && sd)? Math.max(0, dayNum({y: sd.y, m: sd.m, d: sd.d}) - dayNum(dd)) : 0; tot = p * (1 + rate * (stub / 365 + (KN[n] || (n - 1)) / 12)); ESTIMATED++; }
    
    var inst = {}, k0 = key(sd.y, sd.m);
    var un = paid - list.length, lp = Math.max(0, recvPr - lPr) / Math.max(un, 1), ly = Math.max(0, recvTot - lPay) / Math.max(un, 1), lf = Math.max(0, recvFee - lFee) / Math.max(un, 1);
    for(var i = 0; i < paid; i++){
      var x = i < list.length? list[i] : {pr: lp, pay: ly, fee: lf, dt: null};
      set[k0 + i] = 1; inst[k0 + i] = {pr: x.pr, pay: x.pay, fee: x.fee, bank: x.pay - x.fee, net: x.pay - x.fee - x.pr, paid: true, dt: x.dt};
    }
    var rem = n - paid;
    if(rem > 0 && outst > 0.005){
      var apr = outst / rem, apay = Math.max(outst, tot - recvTot) / rem, afee = apr * (n > 3? 0.03 : 0.01);
      for(var j = 0; j < rem; j++){ set[k0 + paid + j] = 1; inst[k0 + paid + j] = {pr: apr, pay: apay, fee: afee, bank: apay - afee, net: apay - afee - apr, paid: false}; }
    }
    
    var loanObj = { loanId: loanId, amountLent: p, disbursedAmount: p, tenure: n, interestRate: rate * 100, disbursedDate: dd, repaymentStartDate: sd, status: st, paidCount: paid, inst: inst };
    LOANS.push(loanObj);
    
    // Save to IndexedDB asynchronously
    await dbUpsert("loans", loanObj);
  }
  
  var sb = document.getElementById("sortBy").value;
  if(sb !== "file") LOANS.sort(function(a,b){ if(!a.disbursedDate) return 1; if(!b.disbursedDate) return -1; var x = dayNum(a.disbursedDate), y = dayNum(b.disbursedDate); return sb === "desc"? y - x : x - y; });
  MONTHS = Object.keys(set).map(Number).sort(function(a,b){ return a - b; });
  
  var msg = document.getElementById("msg");
  msg.textContent = "Successfully seeded " + LOANS.length + " loans into IndexedDB!";
  renderMatrix();
}

function renderMatrix(){
  var all = {}, pend = {}, F = ["pay","fee","bank","pr","net"];
  MONTHS.forEach(function(k){ all[k] = {}; pend[k] = {}; F.forEach(function(f){ all[k][f] = 0; pend[k][f] = 0; }); });
  var rec = {bank: 0, pr: 0};
  
  LOANS.forEach(function(l){ MONTHS.forEach(function(k){ var c = l.inst[k]; if(!c) return;
    F.forEach(function(f){ all[k][f] += c[f]; if(!c.paid) pend[k][f] += c[f]; });
    if(c.paid){ rec.bank += c.bank; rec.pr += c.pr; }
  }); });
  
  var inv = LOANS.reduce(function(a,l){ return a + l.amountLent; }, 0);
  
  // Table 1
  var h = '<table><thead><tr><th class="l">Loan ID</th><th>Tenure</th><th>Invested</th><th>Disbursed on</th>';
  MONTHS.forEach(function(k){ h += "<th>" + label(k) + "</th>"; });
  h += '</tr></thead><tbody><tr class="tot"><td class="l">TOTAL (all)</td><td></td><td>' + fmt(inv) + '</td><td></td>';
  MONTHS.forEach(function(k){ h += "<td>" + fmt(all[k].pr) + "</td>"; });
  h += "</tr>";
  LOANS.forEach(function(l){
    h += '<tr><td class="l">' + l.loanId + '</td><td>' + l.tenure + '</td><td>' + fmt(l.amountLent) + '</td><td>' + (l.disbursedDate ? l.disbursedDate.d + " " + MN[l.disbursedDate.m] + " " + l.disbursedDate.y : "") + '</td>';
    MONTHS.forEach(function(k){ var x = l.inst[k]; h += x ? (x.paid ? '<td class="ok">✓ ' + fmt(x.pr) + "</td>" : "<td>" + fmt(x.pr) + "</td>") : '<td class="mut">–</td>'; });
    h += "</tr>";
  });
  document.getElementById("w1").innerHTML = h + "</tbody></table>";

  // Table 2
  var sub = ["In bank","Platform fee","Principal","Net profit"], fl = ["bank","fee","pr","net"];
  h = '<table><thead><tr><th class="l" rowspan="2">Loan ID</th><th rowspan="2">Tenure</th><th rowspan="2">Invested</th><th rowspan="2">Disbursed on</th>';
  MONTHS.forEach(function(k){ h += '<th colspan="4">' + label(k) + "</th>"; });
  h += '</tr><tr class="h2">';
  MONTHS.forEach(function(){ sub.forEach(function(s){ h += "<th>" + s + "</th>"; }); });
  h += '</tr></thead><tbody><tr class="tot"><td class="l">TOTAL (all)</td><td></td><td>' + fmt(inv) + "</td><td></td>";
  MONTHS.forEach(function(k){ fl.forEach(function(f){ h += "<td>" + fmt(all[k][f]) + "</td>"; }); });
  h += "</tr>";
  LOANS.forEach(function(l){
    h += '<tr><td class="l">' + l.loanId + '</td><td>' + l.tenure + '</td><td>' + fmt(l.amountLent) + '</td><td>' + (l.disbursedDate ? l.disbursedDate.d + " " + MN[l.disbursedDate.m] + " " + l.disbursedDate.y : "") + '</td>';
    MONTHS.forEach(function(k){ var x = l.inst[k]; fl.forEach(function(f,i){ h += x ? (x.paid ? '<td class="ok">' + (i == 0 ? "✓ " : "") + fmt(x[f]) + "</td>" : "<td>" + fmt(x[f]) + "</td>") : '<td class="mut">–</td>'; }); });
    h += "</tr>";
  });
  document.getElementById("w2").innerHTML = h + "</tbody></table>";
}

function readFile(file, done){
  var rd = new FileReader();
  rd.onload = function(ev){
    try{
      var wb = XLSX.read(ev.target.result, {type: "array", cellDates: true}), found = null;
      wb.SheetNames.forEach(function(sn){
        if(found) return;
        var a = XLSX.utils.sheet_to_json(wb.Sheets[sn], {header: 1, defval: null, raw: true}), hi = -1;
        function ok(i){ return a[i] && a[i].some(function(c){ return String(c).replace(/\s+/g, " ").trim() == "Loan ID"; }); }
        if(ok(HEADER_ROW - 1)) hi = HEADER_ROW - 1; else for(var i = 0; i < a.length; i++){ if(ok(i)){ hi = i; break; } }
        if(hi >= 0) found = {a: a, hi: hi};
      });
      if(!found) throw new Error("could not find header row containing “Loan ID”");
      var hd = found.a[found.hi].map(function(c){ return c == null ? "" : String(c).replace(/\s+/g, " ").trim(); });
      var rows = found.a.slice(found.hi + 1).filter(function(r){ return r && r.some(function(c){ return c != null && c !== ""; }); }).map(function(r){
        var o = {}; hd.forEach(function(h, i){ if(h) o[h] = r[i] === undefined ? null : r[i]; }); return o;
      }).filter(function(r){ return r["Loan ID"]; });
      done(rows);
    }catch(err){ document.getElementById("msg").textContent = "Error reading " + file.name + ": " + err.message; }
  };
  rd.readAsArrayBuffer(file);
}

var STSEL = {};
document.getElementById("fInvestment").addEventListener("change", function(e){
  var file = e.target.files[0]; if(!file) return;
  readFile(file, function(rows){
    ROWS = rows;
    var cnt = {}; rows.forEach(function(r){ var s = String(pick(r, ["Loan Status"]) || "UNKNOWN").toUpperCase(); cnt[s] = (cnt[s] || 0) + 1; });
    STSEL = {}; var h = "";
    Object.keys(cnt).sort().forEach(function(s){ STSEL[s] = !(s === "CLOSED" || s === "CANCELLED"); h += '<label><input type="checkbox" data-st="' + s + '"' + (STSEL[s] ? " checked" : "") + '> ' + s + ' (' + cnt[s] + ')</label>'; });
    document.getElementById("stBox").innerHTML = h;
    document.querySelectorAll("#stBox input").forEach(function(inp){ inp.addEventListener("change", function(){ STSEL[inp.getAttribute("data-st")] = inp.checked; processAndStoreData(); }); });
    processAndStoreData();
  });
});

document.getElementById("fRepayment").addEventListener("change", function(e){
  var file = e.target.files[0]; if(!file) return;
  readFile(file, function(rows){ REPAY = rows; if(ROWS.length) processAndStoreData(); });
});

// Manual Gmail Sync UI Handlers
// Add or update your DOMContentLoaded listener in dashboard.js
document.addEventListener("DOMContentLoaded", async () => {
    try {
        // Open IndexedDB and load existing stored data on startup
        const db = await openDB(); // Assumes openDB is defined in db.js or dashboard.js
        const storedLoans = await getAllFromStore(db, "loans");
        const storedPayouts = await getAllFromStore(db, "dailyPayouts");

        if (storedLoans.length > 0 || storedPayouts.length > 0) {
            document.getElementById("msg").style.display = "none";
            // Call your existing render/matrix calculation function here
            renderMatrix(storedLoans, storedPayouts);
        }
    } catch (err) {
        console.error("Error loading data from IndexedDB on startup:", err);
    }
});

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