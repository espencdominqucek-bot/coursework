const DB_NAME = 'coursework-editor-history';
const STORE_NAME = 'documents';
let refreshQueued = false;

function openDatabase() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, 1);
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

async function getDocuments() {
  const db = await openDatabase();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(STORE_NAME, 'readonly');
    const request = transaction.objectStore(STORE_NAME).getAll();
    request.onsuccess = () => resolve(request.result.sort((a, b) => (b.updatedAt || '').localeCompare(a.updatedAt || '')));
    request.onerror = () => reject(request.error);
    transaction.oncomplete = () => db.close();
  });
}

async function renameDocument(id, fileName) {
  const db = await openDatabase();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(STORE_NAME, 'readwrite');
    const store = transaction.objectStore(STORE_NAME);
    const request = store.get(id);
    request.onsuccess = () => {
      if (!request.result) return reject(new Error('Document not found in browser storage.'));
      request.result.fileName = fileName;
      request.result.updatedAt = new Date().toISOString();
      store.put(request.result);
    };
    request.onerror = () => reject(request.error);
    transaction.oncomplete = () => { db.close(); resolve(); };
    transaction.onerror = () => { db.close(); reject(transaction.error); };
  });
}

function refreshHistory() {
  const launcher = document.querySelector('#document-history-launcher');
  const panel = document.querySelector('#document-history-panel');
  if (!launcher || !panel) return;
  const wasOpen = !panel.hidden;
  if (wasOpen) launcher.click();
  launcher.click();
  if (!wasOpen) launcher.click();
}

async function addRenameControls() {
  if (refreshQueued) return;
  refreshQueued = true;
  try {
    const records = await getDocuments();
    const rows = [...document.querySelectorAll('#document-history-panel .dh-doc')];
    rows.forEach((row, index) => {
      const record = records[index];
      if (!record || row.querySelector('.dh-rename')) return;
      const actions = row.querySelector('.dh-actions');
      if (!actions) return;

      const rename = document.createElement('button');
      rename.type = 'button';
      rename.className = 'dh-action dh-rename';
      rename.textContent = 'Rename';
      rename.addEventListener('click', async () => {
        const current = record.fileName || 'Untitled.docx';
        const entered = window.prompt('New DOCX file name:', current);
        if (entered === null) return;
        let nextName = entered.trim();
        if (!nextName) {
          window.alert('Please enter a file name.');
          return;
        }
        if (!nextName.toLowerCase().endsWith('.docx')) nextName += '.docx';
        try {
          await renameDocument(record.id, nextName);
          refreshHistory();
        } catch {
          window.alert('Could not rename this file in browser storage.');
        }
      });
      actions.prepend(rename);
      const deleteButton = actions.querySelector('.dh-delete');
      if (deleteButton) deleteButton.textContent = 'Delete this file';
    });
  } catch {
    // The main history panel displays the storage error if IndexedDB is unavailable.
  } finally {
    refreshQueued = false;
  }
}

const observer = new MutationObserver(() => addRenameControls());
observer.observe(document.body, { childList: true, subtree: true });
addRenameControls();
