const DB_NAME = 'coursework-editor-history';
const STORE_NAME = 'documents';
let updating = false;

function openDatabase() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, 1);
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error || new Error('Could not open document history.'));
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
    transaction.onerror = () => { db.close(); reject(transaction.error); };
  });
}

async function updateDocumentName(id, fileName) {
  const db = await openDatabase();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(STORE_NAME, 'readwrite');
    const store = transaction.objectStore(STORE_NAME);
    const request = store.get(id);
    request.onsuccess = () => {
      const record = request.result;
      if (!record) {
        transaction.abort();
        reject(new Error('Document not found.'));
        return;
      }
      record.fileName = fileName;
      record.updatedAt = new Date().toISOString();
      store.put(record);
    };
    request.onerror = () => reject(request.error);
    transaction.oncomplete = () => { db.close(); resolve(); };
    transaction.onerror = () => { db.close(); reject(transaction.error); };
    transaction.onabort = () => { db.close(); reject(transaction.error || new Error('Rename was cancelled.')); };
  });
}

async function addRenameButtons() {
  if (updating) return;
  updating = true;
  try {
    const records = await getDocuments();
    const rows = [...document.querySelectorAll('#document-history-panel .dh-doc')];
    rows.forEach((row, index) => {
      if (row.querySelector('.dh-rename')) return;
      const record = records[index];
      const actions = row.querySelector('.dh-actions');
      if (!record || !actions) return;

      const button = document.createElement('button');
      button.type = 'button';
      button.className = 'dh-action dh-rename';
      button.textContent = 'Rename file';
      button.addEventListener('click', async () => {
        const entered = window.prompt('Enter a new name for this DOCX file:', record.fileName || 'Untitled.docx');
        if (entered === null) return;
        let fileName = entered.trim();
        if (!fileName) {
          window.alert('File name cannot be empty.');
          return;
        }
        fileName = fileName.replace(/\\/g, '-').replace(/[/:*?"<>|]/g, '-');
        if (!fileName.toLowerCase().endsWith('.docx')) fileName += '.docx';
        try {
          await updateDocumentName(record.id, fileName);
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
      actions.prepend(button);

      const deleteButton = actions.querySelector('.dh-delete');
      if (deleteButton) deleteButton.textContent = 'Delete this file';
    });
  } catch {
    // Leave the history panel usable if browser storage is unavailable.
  } finally {
    updating = false;
  }
}

const observer = new MutationObserver(() => addRenameButtons());
observer.observe(document.body, { childList: true, subtree: true });
addRenameButtons();
