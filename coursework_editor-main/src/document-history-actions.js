const DB_NAME = 'coursework-editor-history';
const DB_VERSION = 1;
const STORE_NAME = 'documents';
let updateInProgress = false;

function openDatabase() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    // This module can run before the history module. Ensure the store exists if it
    // is the first code to create the database.
    request.onupgradeneeded = () => {
      if (!request.result.objectStoreNames.contains(STORE_NAME)) {
        request.result.createObjectStore(STORE_NAME, { keyPath: 'id' });
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error || new Error('Could not open document history.'));
  });
}

async function getDocuments() {
  const db = await openDatabase();
  return new Promise((resolve, reject) => {
    let records;
    const transaction = db.transaction(STORE_NAME, 'readonly');
    const request = transaction.objectStore(STORE_NAME).getAll();
    request.onsuccess = () => {
      records = request.result.sort((a, b) => (b.updatedAt || '').localeCompare(a.updatedAt || ''));
    };
    request.onerror = () => reject(request.error);
    transaction.oncomplete = () => { db.close(); resolve(records || []); };
    transaction.onerror = () => { db.close(); reject(transaction.error); };
  });
}

async function renameDocument(id, fileName) {
  const db = await openDatabase();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(STORE_NAME, 'readwrite');
    const store = transaction.objectStore(STORE_NAME);
    const request = store.get(id);
    request.onsuccess = () => {
      if (!request.result) {
        transaction.abort();
        return;
      }
      const record = request.result;
      record.fileName = fileName;
      record.updatedAt = new Date().toISOString();
      store.put(record);
    };
    request.onerror = () => reject(request.error);
    transaction.oncomplete = () => { db.close(); resolve(); };
    transaction.onerror = () => { db.close(); reject(transaction.error); };
    transaction.onabort = () => { db.close(); reject(transaction.error || new Error('Document was not found.')); };
  });
}

async function addRenameControls() {
  if (updateInProgress) return;
  updateInProgress = true;
  try {
    const records = await getDocuments();
    const rows = [...document.querySelectorAll('#document-history-panel .dh-doc')];
    rows.forEach((row, index) => {
      const record = records[index];
      const actions = row.querySelector('.dh-actions');
      if (!record || !actions || row.querySelector('.dh-rename')) return;

      const renameButton = document.createElement('button');
      renameButton.type = 'button';
      renameButton.className = 'dh-action dh-rename';
      renameButton.textContent = 'Rename file';
      renameButton.addEventListener('click', async () => {
        // Read the latest name so repeated renames do not use a stale value.
        let currentRecord;
        try {
          currentRecord = (await getDocuments()).find(candidate => candidate.id === record.id);
        } catch {
          window.alert('Could not read this file from browser storage.');
          return;
        }
        const entered = window.prompt('New name for this DOCX:', currentRecord?.fileName || record.fileName || 'Untitled.docx');
        if (entered === null) return;
        let fileName = entered.trim();
        if (!fileName) {
          window.alert('Please enter a file name.');
          return;
        }
        fileName = fileName.replace(/[\\/:*?"<>|]/g, '-');
        if (!fileName.toLowerCase().endsWith('.docx')) fileName += '.docx';
        try {
          await renameDocument(record.id, fileName);
          // Re-render the history card; all versions use record.fileName as their label.
          const launcher = document.querySelector('#document-history-launcher');
          const panel = document.querySelector('#document-history-panel');
          if (launcher && panel && !panel.hidden) {
            launcher.click();
            launcher.click();
          }
        } catch {
          window.alert('Could not rename this file. Please try again.');
        }
      });
      actions.prepend(renameButton);
      const deleteButton = actions.querySelector('.dh-delete');
      if (deleteButton) deleteButton.textContent = 'Delete this file';
    });
  } catch {
    // History itself reports storage errors; avoid disrupting the editor.
  } finally {
    updateInProgress = false;
  }
}

const observer = new MutationObserver(() => { void addRenameControls(); });
observer.observe(document.body, { childList: true, subtree: true });
void addRenameControls();
