// background.js - Service Worker with Smart Date Constraints and Deduplication

// At the very top of background.js
importScripts('lib/xlsx.full.min.js');

// Helper function to get OAuth Token
function getAuthToken(interactive = true) {
  return new Promise((resolve, reject) => {
    chrome.identity.getAuthToken({ interactive: interactive }, (token) => {
      if (chrome.runtime.lastError) {
        reject(chrome.runtime.lastError.message);
      } else {
        resolve(token);
      }
    });
  });
}

// IndexedDB Helper wrapper inside Service Worker if needed, 
// or message passing to dashboard/offscreen. For background sync, we can open IDB directly:
function openDB() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open("LendenTrackerDB", 1);
    request.onerror = () => reject(request.error);
    request.onsuccess = () => resolve(request.result);
    request.onupgradeneeded = (event) => {
      const db = event.target.result;
      if (!db.objectStoreNames.contains("loans")) {
        db.createObjectStore("loans", { keyPath: "loanId" });
      }
      if (!db.objectStoreNames.contains("orders")) {
        db.createObjectStore("orders", { keyPath: "orderId" });
      }
      if (!db.objectStoreNames.contains("dailyPayouts")) {
        db.createObjectStore("dailyPayouts", { keyPath: "id" }); // compound or unique id
      }
    };
  });
}

async function dbUpsert(storeName, data) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(storeName, "readwrite");
    const store = transaction.objectStore(storeName);
    const request = store.put(data); // .put() overwrites if key exists, preventing duplicates!
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

// Calculate date string for Gmail query (YYYY/MM/DD format)
function getDateQuery(daysAgo) {
  const d = new Date();
  d.setDate(d.getDate() - daysAgo);
  const year = d.getFullYear();
  const month = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `after:${year}/${month}/${day}`;
}

// Core sync function supporting sync modes: 'first' (365 days), 'daily' (2 days), or 'manual' (custom days)
async function syncLenDenEmails(mode = 'daily', customDays = 2) {
  const token = await getAuthToken(true);
  
  let days = 2;
  if (mode === 'first') {
    days = 365; // 1 year back for first-time sync
  } else if (mode === 'manual') {
    days = customDays;
  }

  const dateFilter = getDateQuery(days);
  const query = encodeURIComponent(`from:noreply@lendenclub.com ${dateFilter}`);
  const url = `https://gmail.googleapis.com/gmail/v1/users/me/messages?q=${query}`;

  const response = await fetch(url, {
    headers: { Authorization: `Bearer ${token}` }
  });
  const data = await response.json();
  const messages = data.messages || [];
  console.log(`Sync mode [${mode}]: Found ${messages.length} messages from past ${days} days.`);

  // Fetch full message details and parse/upsert into IndexedDB
  for (const msgSummary of messages) {
    const msgRes = await fetch(`https://gmail.googleapis.com/gmail/v1/users/me/messages/${msgSummary.id}`, {
      headers: { Authorization: `Bearer ${token}` }
    });
    const msgData = await msgRes.json();
    
    // Parse email body / snippet / subject for order or payout data
    parseAndStoreEmail(msgData);
  }

  // Mark first sync as completed in storage if it was 'first'
  if (mode === 'first') {
    chrome.storage.local.set({ hasCompletedFirstSync: true });
  }

  return { success: true, count: messages.length };
}

// Helper to decode base64url encoded email body parts
function decodeBase64(base64Data) {
  if (!base64Data) return "";
  try {
    const base64 = base64Data.replace(/-/g, '+').replace(/_/g, '/');
    const jsonPayload = decodeURIComponent(atob(base64).split('').map(c => {
      return '%' + ('00' + c.charCodeAt(0).toString(16)).slice(-2);
    }).join(''));
    return jsonPayload;
  } catch (e) {
    return "";
  }
}

// Recursively extract all text content from email payload parts
function extractEmailBody(payload) {
  let text = "";
  if (payload.body && payload.body.data) {
    text += decodeBase64(payload.body.data) + " ";
  }
  if (payload.parts) {
    for (const part of payload.parts) {
      text += extractEmailBody(part) + " ";
      // Check if part is an attachment with an attachmentId
      if (part.body && part.body.attachmentId) {
        // We can flag or queue this attachment for download if needed
        console.log(`Found attachment in email: ${part.filename} (ID: ${part.body.attachmentId})`);
      }
    }
  }
  return text;
}

// Enhanced parser handling full email body text & attachments
async function parseAndStoreEmail(msgData, token) {
  const headers = msgData.payload.headers;
  const subjectHeader = headers.find(h => h.name === 'Subject')?.value || '';
  
  // Extract full email body text from all MIME parts (handles HTML emails & long templates)
  const fullBodyText = extractEmailBody(msgData.payload);
  const searchableText = `${subjectHeader} ${msgData.snippet || ''} ${fullBodyText}`;

  // 1. Parse Investment / Order Emails
  if (searchableText.toLowerCase().includes("investment") || searchableText.toLowerCase().includes("order") || searchableText.includes("LOAN-")) {
    const loanIdMatch = searchableText.match(/LOAN-[A-Z0-9]+/i);
    const amountMatch = searchableText.match(/(?:Rs\.?|INR)\s*([\d,]+\.?\d*)/i);
    
    if (loanIdMatch) {
      const loanId = loanIdMatch[0].toUpperCase();
      const investedAmount = amountMatch ? parseFloat(amountMatch[1].replace(/,/g, '')) : 500;

      await dbUpsert("loans", {
        loanId: loanId,
        invested: investedAmount,
        source: "gmail_sync_body",
        updatedAt: new Date().toISOString()
      });
    }
  }

  // 2. Parse Payout / Repayment Emails
  if (searchableText.toLowerCase().includes("payout") || searchableText.toLowerCase().includes("repayment") || searchableText.toLowerCase().includes("interest")) {
    const loanIdMatch = searchableText.match(/LOAN-[A-Z0-9]+/i);
    const amountMatch = searchableText.match(/(?:Rs\.?|INR)\s*([\d,]+\.?\d*)/i);

    if (loanIdMatch && amountMatch) {
      const loanId = loanIdMatch[0].toUpperCase();
      const payoutAmount = parseFloat(amountMatch[1].replace(/,/g, ''));
      const payoutId = `${loanId}_${new Date().toISOString().split('T')[0]}`;

      await dbUpsert("dailyPayouts", {
        id: payoutId,
        loanId: loanId,
        amount: payoutAmount,
        source: "gmail_sync_body",
        date: new Date().toISOString().split('T')[0],
        updatedAt: new Date().toISOString()
      });
    }
  }

  // 3. Handle Email Attachments (if LenDenClub sent an attached spreadsheet/report)
  if (msgData.payload.parts) {
    for (const part of msgData.payload.parts) {
      if (part.filename && part.body && part.body.attachmentId) {
        await processEmailAttachment(msgData.id, part.body.attachmentId, part.filename, token);
      }
    }
  }
}

// Download and process email attachments (CSV, XLSX) using SheetJS
async function processEmailAttachment(messageId, attachmentId, filename, token) {
  try {
    const res = await fetch(`https://gmail.googleapis.com/gmail/v1/users/me/messages/${messageId}/attachments/${attachmentId}`, {
      headers: { Authorization: `Bearer ${token}` }
    });
    const data = await res.json();
    if (data.data) {
      // Decode base64 binary safely
      const base64 = data.data.replace(/-/g, '+').replace(/_/g, '/');
      const binaryString = atob(base64);
      const len = binaryString.length;
      const bytes = new Uint8Array(len);
      for (let i = 0; i < len; i++) {
        bytes[i] = binaryString.charCodeAt(i);
      }

      console.log(`Successfully downloaded attachment: ${filename} (${bytes.length} bytes)`);

      // If SheetJS is available in service worker or via importScripts, parse workbook:
      if (typeof XLSX !== 'undefined') {
        const workbook = XLSX.read(bytes, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        const rows = XLSX.utils.sheet_to_json(worksheet);

        console.log(`Parsed ${rows.length} rows from attachment ${filename}`);
        
        // Upsert rows into loans or dailyPayouts depending on columns/structure
        for (const row of rows) {
          const loanId = row['Loan ID'] || row['LoanId'] || row['loan_id'];
          if (loanId) {
            await dbUpsert("loans", {
              loanId: String(loanId).toUpperCase(),
              invested: parseFloat(row['Invested'] || row['Principal'] || 500),
              source: `attachment_${filename}`,
              updatedAt: new Date().toISOString()
            });
          }
        }
      }
    }
  } catch (err) {
    console.error(`Failed to process attachment ${filename}:`, err);
  }
}

// Setup Daily Alarm for automated background sync (checks last 2 days)
chrome.runtime.onInstalled.addListener(async () => {
  console.log("Extension installed. Checking sync status...");
  chrome.storage.local.get(['hasCompletedFirstSync'], async (result) => {
    if (!result.hasCompletedFirstSync) {
      console.log("Running First Sync (Past 1 Year)...");
      try { await syncLenDenEmails('first'); } catch (e) { console.error(e); }
    }
  });

  // Create daily alarm
  chrome.alarms.create("dailyLenDenSync", { periodInMinutes: 1440 }); // 24 hours
});

chrome.alarms.onAlarm.addListener((alarm) => {
  if (alarm.name === "dailyLenDenSync") {
    console.log("Running scheduled daily sync (Past 2 Days)...");
    syncLenDenEmails('daily').catch(err => console.error("Daily sync error:", err));
  }
});

// Message listener for Dashboard manual sync triggers
chrome.runtime.onMessage.addListener((request, sender, sendResponse) => {
  if (request.action === "triggerSync") {
    const mode = request.mode || 'daily';
    const days = request.days || 2;
    syncLenDenEmails(mode, days)
      .then(res => sendResponse(res))
      .catch(err => sendResponse({ success: false, error: err.toString() }));
    return true; // Keep channel open for async response
  }
});