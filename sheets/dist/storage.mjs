import { applyPrepared, prepareCommand, validateWorkbook, SheetsError } from './core.mjs';
import { requireValue } from './schema.mjs';
import { OFFICE_CONTRACT } from './formula-catalog.mjs';
const abortError = () => new SheetsError('CANCELLED', 'Operation cancelled; read the accepted revision before retrying');
function storageError(error) {
  if (error instanceof SheetsError) return error;
  return new SheetsError(error?.name === 'QuotaExceededError' ? 'QUOTA' : error?.name === 'VersionError' ? 'VERSION' : 'STORAGE', 'Local storage failed; the last accepted workbook is retained');
}
export function createSheetsStore({ indexedDB = globalThis.indexedDB, name = 'agentic-sheets-v1', authorize } = {}) {
  requireValue(indexedDB && typeof authorize === 'function', 'AUTHORIZATION', 'Storage and an explicit host policy are required');
  let database;
  function open() {
    if (database) return database;
    database = new Promise((resolve, reject) => {
      const request = indexedDB.open(name, 1);
      let blocked = false;
      request.onupgradeneeded = () => request.result.createObjectStore('workbooks');
      request.onblocked = () => { blocked = true; database = null; reject(new SheetsError('BLOCKED', 'Close other tabs before upgrading local storage')); };
      request.onerror = () => { database = null; reject(storageError(request.error)); };
      request.onsuccess = () => {
        const db = request.result;
        if (blocked) { db.close(); return; }
        db.onversionchange = () => { db.close(); database = null; };
        resolve(db);
      };
    });
    return database;
  }
  async function permitted(operation) {
    let allowed = false;
    try { allowed = await authorize({ operation }); } catch { throw new SheetsError('AUTHORIZATION', 'Host policy check failed'); }
    requireValue(allowed === true, 'FORBIDDEN', 'Host policy rejected this operation');
  }
  async function load() {
    await permitted('read');
    const db = await open();
    return new Promise((resolve, reject) => {
      const tx = db.transaction('workbooks', 'readonly'), request = tx.objectStore('workbooks').get('current');
      let workbook;
      request.onsuccess = () => { try { workbook = request.result ? validateWorkbook(request.result) : null; } catch (error) { tx.abort(); reject(error); } };
      tx.oncomplete = () => resolve(workbook);
      tx.onerror = tx.onabort = () => reject(storageError(tx.error));
    });
  }
  async function commit(command, { signal } = {}) {
    if (signal?.aborted) throw abortError();
    const prepared = await prepareCommand(command);
    await permitted('write');
    if (signal?.aborted) throw abortError();
    const db = await open();
    if (signal?.aborted) throw abortError();
    return new Promise((resolve, reject) => {
      const tx = db.transaction('workbooks', 'readwrite'), store = tx.objectStore('workbooks');
      let outcome, failure;
      const cancel = () => { failure = abortError(); try { tx.abort(); } catch { /* A completed transaction is reconciled by readback. */ } };
      signal?.addEventListener('abort', cancel, { once: true });
      store.get('current').onsuccess = event => {
        try {
          if (signal?.aborted) throw abortError();
          outcome = applyPrepared(event.target.result ?? null, prepared);
          if (!outcome.replayed) store.put(outcome.workbook, 'current');
        } catch (error) { failure = error; tx.abort(); }
      };
      const cleanup = () => signal?.removeEventListener('abort', cancel);
      tx.oncomplete = () => { cleanup(); resolve(outcome); };
      tx.onerror = tx.onabort = () => { cleanup(); reject(storageError(failure ?? tx.error)); };
    });
  }
  /** The office workbook has its own record beside the v1 one, so neither replaces the other. */
  async function loadOffice() {
    await permitted('read');
    const db = await open();
    return new Promise((resolve, reject) => {
      const tx = db.transaction('workbooks', 'readonly'), request = tx.objectStore('workbooks').get('office');
      tx.oncomplete = () => resolve(request.result?.book?.contract === OFFICE_CONTRACT ? request.result : null);
      tx.onerror = tx.onabort = () => reject(storageError(tx.error));
    });
  }
  /** Save when `expected` still names the stored version. Another tab's newer save is never overwritten. A null book removes the record. */
  async function saveOffice(book, expected) {
    await permitted('write');
    const db = await open(), version = book ? crypto.randomUUID() : null;
    return new Promise((resolve, reject) => {
      const tx = db.transaction('workbooks', 'readwrite'), store = tx.objectStore('workbooks');
      let failure;
      store.get('office').onsuccess = event => {
        try {
          requireValue((event.target.result?.version ?? null) === expected, 'CONFLICT', 'This workbook changed in another tab. Download a snapshot to keep your edits, then reload');
          if (book) store.put({ version, book }, 'office'); else store.delete('office');
        } catch (error) { failure = error; tx.abort(); }
      };
      tx.oncomplete = () => resolve(version);
      tx.onerror = tx.onabort = () => reject(storageError(failure ?? tx.error));
    });
  }
  async function close() { if (database) (await database).close(); database = null; }
  return { load, commit, loadOffice, saveOffice, close };
}
