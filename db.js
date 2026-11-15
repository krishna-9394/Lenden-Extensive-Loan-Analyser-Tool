// db.js - IndexedDB Wrapper for Lenden Extensive Loan Analyser Tool

const DB_NAME = "LendenTrackerDB";
const DB_VERSION = 1;

function openDB() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);

    request.onerror = (event) => {
      console.error("IndexedDB error:", event.target.error);
      reject("Error opening database.");
    };

    request.onsuccess = (event) => {
      resolve(event.target.result);
    };

    request.onupgradeneeded = (event) => {
      const db = event.target.result;

      // 1. Orders Store (Key: orderId)
      if (!db.objectStoreNames.contains("orders")) {
        db.createObjectStore("orders", { keyPath: "orderId" });
      }

      // 2. Loans Store (Key: loanId, Index: orderId)
      if (!db.objectStoreNames.contains("loans")) {
        const loanStore = db.createObjectStore("loans", { keyPath: "loanId" });
        loanStore.createIndex("orderId", "orderId", { unique: false });
      }

      // 3. Daily Payouts Store (Key: id, Index: date)
      if (!db.objectStoreNames.contains("dailyPayouts")) {
        const payoutStore = db.createObjectStore("dailyPayouts", { keyPath: "id" });
        payoutStore.createIndex("date", "date", { unique: false });
      }
    };
  });
}

// Generic Upsert Helper
async function dbUpsert(storeName, data) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(storeName, "readwrite");
    const store = transaction.objectStore(storeName);
    const request = store.put(data);

    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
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