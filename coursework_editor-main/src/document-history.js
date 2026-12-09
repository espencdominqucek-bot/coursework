const DB_NAME = 'coursework-editor-history';
const DB_VERSION = 1;
const STORE_NAME = 'documents';
const ACTIVE_KEY = 'coursework-editor-active-document';
const MAX_FILE_SIZE = 20 * 1024 * 1024;
const MAX_SNAPSHOTS = 40;

function openDatabase() {
  return new Promise((resolve, reject) => {
    if (!('indexedDB' in window)) return reject(new Error('IndexedDB is unavailable.'));
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      if (!request.result.objectStoreNames.contains(STORE_NAME)) {
        request.result.createObjectStore(STORE_NAME, { keyPath: 'id' });
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error || new Error('Could not open browser storage.'));
  });
}

async function storeRequest(mode, action) {
  const db = await openDatabase();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(STORE_NAME, mode);
    const request = action(transaction.objectStore(STORE_NAME));
    let result;
    request.onsuccess = () => { result = request.result; };
    request.onerror = () => reject(request.error);
    transaction.oncomplete = () => { db.close(); resolve(result); };
    transaction.onerror = () => { db.close(); reject(transaction.error); };
    transaction.onabort = () => { db.close(); reject(transaction.error || new Error('Storage operation was cancelled.')); };
  });
}

const getAllDocuments = () => storeRequest('readonly', store => store.getAll());
const getDocument = id => storeRequest('readonly', store => store.get(id));
const putDocument = record => storeRequest('readwrite', store => store.put(record));
const deleteDocument = id => storeRequest('readwrite', store => store.delete(id));

let activeDocumentId = null;
let restoreDocumentId = null;
let saveTimer;
let uiRoot;
let skipSnapshotUntil = 0;

try { activeDocumentId = localStorage.getItem(ACTIVE_KEY); } catch { /* Storage can be disabled by browser settings. */ }

function flash(message) {
  const status = document.querySelector('#document-history-status');
  if (!status) return;
  status.textContent = message;
  status.hidden = false;
  clearTimeout(flash.timer);
  flash.timer = setTimeout(() => { status.hidden = true; }, 4500);
}

function activeKeySet(id) {
  activeDocumentId = id;
  try { if (id) localStorage.setItem(ACTIVE_KEY, id); else localStorage.removeItem(ACTIVE_KEY); }
  catch { flash('Browser local storage is disabled; reload restoration may not work.'); }
}

async function persistSnapshot(html) {
  if (!activeDocumentId || !html) return;
  try {
    const record = await getDocument(activeDocumentId);
    if (!record) return;
    const snapshots = record.snapshots || [];
    if (snapshots.at(-1)?.html !== html) {
      snapshots.push({ html, savedAt: new Date().toISOString() });
      if (snapshots.length > MAX_SNAPSHOTS) snapshots.splice(0, snapshots.length - MAX_SNAPSHOTS);
    }
    record.snapshots = snapshots;
    record.updatedAt = new Date().toISOString();
    await putDocument(record);
    renderHistory();
  } catch {
    flash('Could not save local history. Check this browser’s storage space.');
  }
}

function dispatchEditorInput(editor) {
  skipSnapshotUntil = Date.now() + 1200;
  editor.dispatchEvent(new Event('input', { bubbles: true }));
}

function waitFor(selector, timeout = 12000) {
  return new Promise((resolve, reject) => {
    const started = Date.now();
    const check = () => {
      const element = document.querySelector(selector);
      if (element) return resolve(element);
      if (Date.now() - started > timeout) return reject(new Error(`Could not find ${selector}.`));
      setTimeout(check, 100);
    };
    check();
  });
}

async function restoreRecord(id, snapshotIndex = null) {
  try {
    const record = await getDocument(id);
    if (!record?.source) throw new Error('The saved DOCX is missing from this browser.');

    // The uploader is hidden while a document is open. Reset to the upload view first.
    let fileInput = document.querySelector('input[type="file"][accept=".docx"]');
    if (!fileInput) {
      const newButton = [...document.querySelectorAll('button')].find(button => button.textContent.trim() === 'New');
      if (!newButton) throw new Error('Could not return to the upload screen.');
      newButton.click();
      fileInput = await waitFor('input[type="file"][accept=".docx"]');
    }

    restoreDocumentId = id;
    activeKeySet(id);
    const transfer = new DataTransfer();
    transfer.items.add(new File([record.source], record.fileName, {
      type: record.source.type || 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    }));
    fileInput.files = transfer.files;
    fileInput.dispatchEvent(new Event('change', { bubbles: true }));

    const editor = await waitFor('.rich-editor');
    // Let Mammoth finish loading and React mount the editor before applying a saved version.
    await new Promise(resolve => setTimeout(resolve, 50));
    const latest = await getDocument(id);
    const index = snapshotIndex ?? Math.max(0, (latest.snapshots?.length || 1) - 1);
    const snapshot = latest.snapshots?.[index];
    if (snapshot?.html != null && snapshot.html !== '') {
      editor.innerHTML = snapshot.html;
      dispatchEditorInput(editor);
    }
    restoreDocumentId = null;
    renderHistory();
  } catch (error) {
    restoreDocumentId = null;
    flash(error.message || 'Could not restore this document.');
  }
}

function addStyles() {
  const style = document.createElement('style');
  style.textContent = `
    #document-history-launcher{position:fixed;right:20px;bottom:20px;z-index:10000;border:0;border-radius:999px;padding:12px 18px;background:#6457d9;color:#fff;font:700 13px 'DM Sans',sans-serif;box-shadow:0 6px 24px #30256a33;cursor:pointer}
    #document-history-panel{position:fixed;right:20px;bottom:76px;z-index:10000;width:min(380px,calc(100vw - 32px));max-height:min(70vh,620px);overflow:auto;padding:16px;border:1px solid #e6e6ef;border-radius:14px;background:#fff;box-shadow:0 14px 48px #20233a33;color:#20233a;font:13px 'DM Sans',sans-serif}
    #document-history-panel[hidden],#document-history-status[hidden]{display:none}
    .dh-head{display:flex;justify-content:space-between;align-items:center;margin-bottom:12px}.dh-head strong{font-size:15px}.dh-close,.dh-action{border:0;border-radius:7px;padding:7px 10px;background:#f1f0fb;color:#5146b9;font-weight:700;cursor:pointer}.dh-doc{padding:11px 0;border-top:1px solid #eeeef4}.dh-doc-title{font-weight:700;overflow-wrap:anywhere}.dh-meta{margin:4px 0 8px;color:#777b91;font-size:11px}.dh-actions{display:flex;gap:7px;flex-wrap:wrap}.dh-versions{display:grid;gap:5px;margin-top:8px}.dh-version{display:flex;justify-content:space-between;gap:8px;text-align:left;border:1px solid #eeeef4;border-radius:7px;padding:7px;background:#fff;color:#36384c;cursor:pointer}.dh-empty{color:#777b91;padding:14px 0}.dh-delete{background:#fff0f0;color:#a33}
    #document-history-status{position:fixed;left:50%;bottom:22px;transform:translateX(-50%);z-index:10001;padding:10px 14px;border-radius:8px;background:#252741;color:#fff;font:12px 'DM Sans',sans-serif;box-shadow:0 4px 20px #0002}
    @media(max-width:520px){#document-history-launcher{right:12px;bottom:12px}#document-history-panel{right:12px;bottom:66px}}
  `;
  document.head.append(style);
}

function makeButton(label, className, action) {
  const button = document.createElement('button');
  button.type = 'button';
  button.className = className;
  button.textContent = label;
  button.addEventListener('click', action);
  return button;
}

async function renderHistory() {
  if (!uiRoot) return;
  const list = uiRoot.querySelector('.dh-list');
  list.replaceChildren();
  try {
    const records = (await getAllDocuments()).sort((a, b) => (b.updatedAt || '').localeCompare(a.updatedAt || ''));
    if (!records.length) {
      const empty = document.createElement('div');
      empty.className = 'dh-empty';
      empty.textContent = 'Uploaded DOCX files and saved versions appear here. They are stored only in this browser.';
      list.append(empty);
      return;
    }
    for (const record of records) {
      const item = document.createElement('section');
      item.className = 'dh-doc';
      const title = document.createElement('div');
      title.className = 'dh-doc-title';
      title.textContent = record.fileName || 'Untitled.docx';
      const meta = document.createElement('div');
      meta.className = 'dh-meta';
      meta.textContent = `${record.snapshots?.filter(snapshot => snapshot.html).length || 0} saved versions · Updated ${record.updatedAt ? new Date(record.updatedAt).toLocaleString() : 'just now'}`;
      const actions = document.createElement('div');
      actions.className = 'dh-actions';
      actions.append(
        makeButton('Open latest', 'dh-action', () => restoreRecord(record.id)),
        makeButton('Delete', 'dh-action dh-delete', async () => {
          try {
            await deleteDocument(record.id);
            if (activeDocumentId === record.id) activeKeySet(null);
            renderHistory();
          } catch { flash('Could not delete this document from browser storage.'); }
        }),
      );
      const versions = document.createElement('div');
      versions.className = 'dh-versions';
      (record.snapshots || []).filter(snapshot => snapshot.html).forEach((snapshot, index) => {
        const version = makeButton(`Version ${index + 1}`, 'dh-version', () => restoreRecord(record.id, index));
        const date = document.createElement('small');
        date.textContent = snapshot.savedAt ? new Date(snapshot.savedAt).toLocaleString() : '';
        version.append(date);
        versions.append(version);
      });
      item.append(title, meta, actions, versions);
      list.append(item);
    }
  } catch {
    const error = document.createElement('div');
    error.className = 'dh-empty';
    error.textContent = 'Browser storage is unavailable. Enable site storage in your browser and reload.';
    list.append(error);
  }
}

function createHistoryUI() {
  const launcher = makeButton('DOCX History', '', () => {
    const panel = document.querySelector('#document-history-panel');
    panel.hidden = !panel.hidden;
    if (!panel.hidden) renderHistory();
  });
  launcher.id = 'document-history-launcher';
  const panel = document.createElement('aside');
  panel.id = 'document-history-panel';
  panel.hidden = true;
  const heading = document.createElement('div');
  heading.className = 'dh-head';
  const title = document.createElement('strong');
  title.textContent = 'DOCX document history';
  heading.append(title, makeButton('Close', 'dh-close', () => { panel.hidden = true; }));
  const list = document.createElement('div');
  list.className = 'dh-list';
  panel.append(heading, list);
  const status = document.createElement('div');
  status.id = 'document-history-status';
  status.hidden = true;
  document.body.append(launcher, panel, status);
  uiRoot = panel;
}

function acceptedDocx(file) {
  return file && file.name.toLowerCase().endsWith('.docx') && file.size <= MAX_FILE_SIZE;
}

async function saveUploadedFile(file, id) {
  const previous = restoreDocumentId ? await getDocument(id) : null;
  const record = {
    id,
    fileName: previous?.fileName || file.name,
    source: previous?.source || file,
    snapshots: previous?.snapshots?.length ? previous.snapshots : [],
    updatedAt: new Date().toISOString(),
  };
  await putDocument(record);
  renderHistory();

  // Wait for Mammoth and the React upload handler to finish before saving the original version.
  const editor = await waitFor('.rich-editor');
  if (!record.snapshots.length) {
    record.snapshots = [{ html: editor.innerHTML, savedAt: new Date().toISOString() }];
    record.updatedAt = new Date().toISOString();
    await putDocument(record);
    renderHistory();
  }
}

async function initialize() {
  addStyles();
  createHistoryUI();
  await renderHistory();

  document.addEventListener('change', event => {
    const input = event.target;
    if (!(input instanceof HTMLInputElement) || input.type !== 'file' || !acceptedDocx(input.files?.[0])) return;
    const file = input.files[0];
    const id = restoreDocumentId || crypto.randomUUID();
    activeKeySet(id);
    saveUploadedFile(file, id).catch(() => flash('Could not save this DOCX locally. Check available browser storage.'));
  }, true);

  // The app's drag-and-drop handler currently calls event.prevent(event); intercept the drop
  // before that handler and route the file through the normal upload input instead.
  document.addEventListener('drop', event => {
    const card = event.target instanceof Element ? event.target.closest('.upload-card') : null;
    const file = event.dataTransfer?.files?.[0];
    if (!card || !acceptedDocx(file)) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    const input = card.querySelector('input[type="file"]');
    if (!input) return;
    const transfer = new DataTransfer();
    transfer.items.add(file);
    input.files = transfer.files;
    input.dispatchEvent(new Event('change', { bubbles: true }));
  }, true);

  document.addEventListener('input', event => {
    if (Date.now() < skipSnapshotUntil || !event.target?.matches?.('.rich-editor')) return;
    clearTimeout(saveTimer);
    const editor = event.target;
    saveTimer = setTimeout(() => persistSnapshot(editor.innerHTML), 500);
  });

  let activeId = null;
  try { activeId = localStorage.getItem(ACTIVE_KEY); } catch { /* Ignore disabled local storage. */ }
  if (activeId) setTimeout(() => restoreRecord(activeId), 0);
}

initialize().catch(() => flash('DOCX history could not be initialized in this browser.'));
