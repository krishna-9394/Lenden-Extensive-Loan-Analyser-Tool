// db.js - IndexedDB Wrapper for Lenden Extensive Loan Analyser Tool

const DB_NAME = "LendenTrackerDB";
const DB_VERSION = 2;

function openDB() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);

    request.onerror = (event) => {
      console.error("IndexedDB error:", event.target.error);
      reject("Error opening database.");
    };

    request.onsuccess = (event) => {
      event.target.result.onversionchange = () => event.target.result.close();
      resolve(event.target.result);
    };

    request.onupgradeneeded = (event) => {
      const db = event.target.result;

      // Orders remain keyed by the platform's order ID.
      if (!db.objectStoreNames.contains("orders")) {
        db.createObjectStore("orders", { keyPath: "orderId" });
      }

      // 2. Loans Store (Key: loanId, Index: orderId)
      const loanStore = db.objectStoreNames.contains("loans")
        ? event.target.transaction.objectStore("loans")
        : db.createObjectStore("loans", { keyPath: "loanId" });
      if (!loanStore.indexNames.contains("orderId")) loanStore.createIndex("orderId", "orderId", { unique: false });

      // 3. Daily Payouts Store (Key: id, Index: date)
      const payoutStore = db.objectStoreNames.contains("dailyPayouts")
        ? event.target.transaction.objectStore("dailyPayouts")
        : db.createObjectStore("dailyPayouts", { keyPath: "id" });
      if (!payoutStore.indexNames.contains("date")) payoutStore.createIndex("date", "date", { unique: false });

      // Email-backed account activity is stored separately from loan records.
      if (!db.objectStoreNames.contains("walletCredits")) {
        db.createObjectStore("walletCredits", { keyPath: "id" });
      }

      const repayments = db.objectStoreNames.contains("repayments")
        ? event.target.transaction.objectStore("repayments")
        : db.createObjectStore("repayments", { keyPath: "id" });
      if (!repayments.indexNames.contains("loanId")) repayments.createIndex("loanId", "loanId", { unique: false });
      if (!repayments.indexNames.contains("creditDate")) repayments.createIndex("creditDate", "creditDate", { unique: false });
    };
  });
}

// Generic Upsert Helper
async function dbGet(storeName, key) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(storeName, "readonly");
    const request = transaction.objectStore(storeName).get(key);
    request.onsuccess = () => resolve(request.result || null);
    request.onerror = () => reject(request.error);
  });
}

async function dbUpsert(storeName, data) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(storeName, "readwrite");
    const store = transaction.objectStore(storeName);
    store.put(data);
    transaction.oncomplete = () => resolve(data);
    transaction.onerror = () => reject(transaction.error);
    transaction.onabort = () => reject(transaction.error || new Error("IndexedDB write transaction was aborted."));
  });
}

// Generic Get All Helper
async function dbGetAll(storeName) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(storeName, "readonly");
    const store = transaction.objectStore(storeName);
    const request = store.getAll();

    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}
