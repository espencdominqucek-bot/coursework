const DB_NAME = 'coursework-editor-history';
const DB_VERSION = 1;
const STORE_NAME = 'documents';
const ACTIVE_KEY = 'coursework-editor-active-document';
const MAX_SNAPSHOTS = 40;

function openDatabase() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      if (!request.result.objectStoreNames.contains(STORE_NAME)) {
        request.result.createObjectStore(STORE_NAME, { keyPath: 'id' });
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

async function storeRequest(mode, action) {
  const db = await openDatabase();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(STORE_NAME, mode);
    const request = action(transaction.objectStore(STORE_NAME));
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
    transaction.oncomplete = () => db.close();
    transaction.onerror = () => { db.close(); reject(transaction.error); };
  });
}

const getAllDocuments = () => storeRequest('readonly', store => store.getAll());
const getDocument = id => storeRequest('readonly', store => store.get(id));
const putDocument = documentRecord => storeRequest('readwrite', store => store.put(documentRecord));
const deleteDocument = id => storeRequest('readwrite', store => store.delete(id));

let activeDocumentId = localStorage.getItem(ACTIVE_KEY);
let restoreDocumentId = null;
let saveTimer;
let uiRoot;

function flash(message) {
  const status = document.querySelector('#document-history-status');
  if (!status) return;
  status.textContent = message;
  status.hidden = false;
  clearTimeout(flash.timer);
  flash.timer = setTimeout(() => { status.hidden = true; }, 3500);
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
  editor.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText' }));
}

function waitForEditor(timeout = 10000) {
  return new Promise((resolve, reject) => {
    const started = Date.now();
    const check = () => {
      const editor = document.querySelector('.rich-editor');
      if (editor) return resolve(editor);
      if (Date.now() - started > timeout) return reject(new Error('The editor did not open.'));
      setTimeout(check, 100);
    };
    check();
  });
}

async function restoreRecord(id, snapshotIndex = null) {
  try {
    const record = await getDocument(id);
    if (!record?.source) throw new Error('The original DOCX is no longer available.');
    const fileInput = document.querySelector('input[type="file"][accept=".docx"]');
    if (!fileInput) throw new Error('The DOCX upload control is not available.');

    restoreDocumentId = id;
    activeDocumentId = id;
    localStorage.setItem(ACTIVE_KEY, id);
    const transfer = new DataTransfer();
    transfer.items.add(new File([record.source], record.fileName, { type: record.source.type || 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }));
    fileInput.files = transfer.files;
    fileInput.dispatchEvent(new Event('change', { bubbles: true }));

    const editor = await waitForEditor();
    const latest = await getDocument(id);
    const index = snapshotIndex ?? Math.max(0, (latest.snapshots?.length || 1) - 1);
    const snapshot = latest.snapshots?.[index];
    if (snapshot?.html != null) {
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
    const records = (await getAllDocuments()).sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
    if (!records.length) {
      const empty = document.createElement('div');
      empty.className = 'dh-empty';
      empty.textContent = 'Uploaded DOCX files and their edit versions will appear here. They are stored only in this browser.';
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
      meta.textContent = `${record.snapshots?.length || 0} saved versions · Updated ${new Date(record.updatedAt).toLocaleString()}`;
      const actions = document.createElement('div');
      actions.className = 'dh-actions';
      actions.append(
        makeButton('Open latest', 'dh-action', () => restoreRecord(record.id)),
        makeButton('Delete', 'dh-action dh-delete', async () => {
          await deleteDocument(record.id);
          if (activeDocumentId === record.id) {
            activeDocumentId = null;
            localStorage.removeItem(ACTIVE_KEY);
          }
          renderHistory();
        }),
      );
      const versions = document.createElement('div');
      versions.className = 'dh-versions';
      (record.snapshots || []).forEach((snapshot, index) => {
        const version = makeButton(`Version ${index + 1}`, 'dh-version', () => restoreRecord(record.id, index));
        const date = document.createElement('small');
        date.textContent = new Date(snapshot.savedAt).toLocaleString();
        version.append(date);
        versions.append(version);
      });
      item.append(title, meta, actions, versions);
      list.append(item);
    }
  } catch {
    const error = document.createElement('div');
    error.className = 'dh-empty';
    error.textContent = 'Browser storage is unavailable. Use a supported browser with site storage enabled.';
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

async function initialize() {
  addStyles();
  createHistoryUI();
  await renderHistory();

  document.addEventListener('change', event => {
    const input = event.target;
    if (!(input instanceof HTMLInputElement) || input.type !== 'file' || !input.files?.[0]) return;
    const file = input.files[0];
    if (!file.name.toLowerCase().endsWith('.docx') || file.size > 20 * 1024 * 1024) return;
    const id = restoreDocumentId || crypto.randomUUID();
    const existing = restoreDocumentId ? getDocument(id) : Promise.resolve(null);
    activeDocumentId = id;
    localStorage.setItem(ACTIVE_KEY, id);
    existing.then(record => putDocument({
      id,
      fileName: record?.fileName || file.name,
      source: record?.source || file,
      snapshots: record?.snapshots?.length ? record.snapshots : [{ html: '', savedAt: new Date().toISOString() }],
      updatedAt: new Date().toISOString(),
    })).then(renderHistory).catch(() => flash('Could not save this DOCX in browser storage.'));
    setTimeout(async () => {
      try {
        const editor = await waitForEditor();
        const record = await getDocument(id);
        if (record && !record.snapshots?.some(snapshot => snapshot.html)) {
          record.snapshots = [{ html: editor.innerHTML, savedAt: new Date().toISOString() }];
          await putDocument(record);
          renderHistory();
        }
      } catch { /* The upload flow displays its own error if the DOCX cannot be opened. */ }
    }, 250);
  }, true);

  document.addEventListener('input', event => {
    if (!event.target?.matches?.('.rich-editor')) return;
    clearTimeout(saveTimer);
    saveTimer = setTimeout(() => persistSnapshot(event.target.innerHTML), 500);
  });

  const activeId = localStorage.getItem(ACTIVE_KEY);
  if (activeId) setTimeout(() => restoreRecord(activeId), 0);
}

initialize().catch(() => flash('DOCX history could not be initialized in this browser.'));
