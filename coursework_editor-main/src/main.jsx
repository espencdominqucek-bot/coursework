import React, { useEffect, useRef, useState } from 'react';
import { createRoot } from 'react-dom/client';
import { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType } from 'docx';
import mammoth from 'mammoth';
import './styles.css';

const MAX_FILE_SIZE = 20 * 1024 * 1024;
const MAX_HISTORY = 40;

function inlineRuns(node, inherited = {}) {
  const runs = [];
  for (const child of node.childNodes) {
    if (child.nodeType === Node.TEXT_NODE) {
      if (child.nodeValue) runs.push(new TextRun({ text: child.nodeValue, ...inherited }));
    } else if (child.nodeType === Node.ELEMENT_NODE) {
      const tag = child.tagName.toLowerCase();
      if (tag === 'br') { runs.push(new TextRun({ break: 1 })); continue; }
      const style = { ...inherited, ...(tag === 'b' || tag === 'strong' ? { bold: true } : {}), ...(tag === 'i' || tag === 'em' ? { italics: true } : {}), ...(tag === 'u' ? { underline: {} } : {}), ...(tag === 's' || tag === 'del' ? { strike: true } : {}) };
      runs.push(...inlineRuns(child, style));
    }
  }
  return runs;
}

function htmlToParagraphs(html) {
  const doc = new DOMParser().parseFromString(html, 'text/html');
  const paragraphs = [];
  for (const element of doc.body.children) {
    const tag = element.tagName.toLowerCase();
    if (tag === 'ul' || tag === 'ol') {
      for (const item of element.children) {
        if (item.tagName !== 'LI') continue;
        paragraphs.push(new Paragraph({ children: inlineRuns(item), ...(tag === 'ul' ? { bullet: { indent: 360 } } : { numbering: { reference: 'numbered-list', level: 0 } }), spacing: { after: 100 } }));
      }
      continue;
    }
    if (tag === 'table') {
      for (const row of element.querySelectorAll('tr')) paragraphs.push(new Paragraph({ text: [...row.querySelectorAll('th,td')].map(cell => cell.textContent.trim()).join('  |  '), spacing: { after: 100 } }));
      continue;
    }
    const runs = inlineRuns(element);
    const options = { children: runs.length ? runs : [new TextRun('')], spacing: { after: 160 } };
    if (tag === 'h1') options.heading = HeadingLevel.HEADING_1;
    if (tag === 'h2') options.heading = HeadingLevel.HEADING_2;
    if (tag === 'h3') options.heading = HeadingLevel.HEADING_3;
    if (tag === 'blockquote') options.indent = { left: 360 };
    paragraphs.push(new Paragraph(options));
  }
  return paragraphs.length ? paragraphs : [new Paragraph('')];
}

function App() {
  const fileInput = useRef(null);
  const editor = useRef(null);
  const history = useRef(['']);
  const historyIndex = useRef(0);
  const historyTimer = useRef(null);
  const [docName, setDocName] = useState('');
  const [content, setContent] = useState('');
  const [historyCount, setHistoryCount] = useState(1);
  const [position, setPosition] = useState(0);
  const [words, setWords] = useState(0);
  const [instruction, setInstruction] = useState('Improve clarity');
  const [busy, setBusy] = useState(false);
  const [message, setMessage] = useState('');
  const [error, setError] = useState('');
  const [showHistory, setShowHistory] = useState(false);

  useEffect(() => { if (editor.current) editor.current.innerHTML = content; }, [content]);
  function textOf(html) { return new DOMParser().parseFromString(html, 'text/html').body.textContent || ''; }

  function saveSnapshot(html) {
    if (html === history.current[historyIndex.current]) return;
    const snapshots = history.current.slice(0, historyIndex.current + 1);
    snapshots.push(html);
    if (snapshots.length > MAX_HISTORY) snapshots.shift();
    history.current = snapshots;
    historyIndex.current = snapshots.length - 1;
    setPosition(historyIndex.current);
    setHistoryCount(snapshots.length);
  }

  function resetDocument(html) {
    clearTimeout(historyTimer.current);
    history.current = [html]; historyIndex.current = 0;
    setPosition(0); setHistoryCount(1); setContent(html); setShowHistory(false);
    setWords(textOf(html).trim().split(/\s+/).filter(Boolean).length);
  }

  function onEditorInput() {
    const html = editor.current?.innerHTML || '';
    setWords(textOf(html).trim().split(/\s+/).filter(Boolean).length);
    clearTimeout(historyTimer.current);
    historyTimer.current = setTimeout(() => saveSnapshot(html), 400);
  }

  async function openDocx(file) {
    if (!file) return;
    setError(''); setMessage('');
    if (!file.name.toLowerCase().endsWith('.docx')) { setError('Please choose a .docx file.'); return; }
    if (file.size > MAX_FILE_SIZE) { setError('Please choose a DOCX smaller than 20 MB.'); return; }
    setBusy(true);
    try {
      const result = await mammoth.convertToHtml({ arrayBuffer: await file.arrayBuffer() });
      resetDocument(result.value);
      setDocName(file.name.replace(/\.docx$/i, '') || 'document');
    } catch { setError('Could not read that file. Use a valid, unprotected DOCX.'); }
    finally { setBusy(false); if (fileInput.current) fileInput.current.value = ''; }
  }

  function applyFormat(command, value = null) { editor.current?.focus(); document.execCommand(command, false, value); onEditorInput(); }

  function moveHistory(delta) {
    clearTimeout(historyTimer.current);
    if (editor.current) saveSnapshot(editor.current.innerHTML);
    const next = historyIndex.current + delta;
    if (next < 0 || next >= history.current.length) return;
    historyIndex.current = next; setPosition(next);
    const snapshot = history.current[next];
    setContent(snapshot); setWords(textOf(snapshot).trim().split(/\s+/).filter(Boolean).length);
  }

  function openHistorySnapshot(index) {
    if (index < 0 || index >= history.current.length) return;
    clearTimeout(historyTimer.current);
    historyIndex.current = index; setPosition(index);
    const snapshot = history.current[index];
    setContent(snapshot); setWords(textOf(snapshot).trim().split(/\s+/).filter(Boolean).length);
  }

  async function reviseSelection() {
    const selection = window.getSelection();
    const selectedText = selection?.toString().trim();
    if (!selectedText) { setError('Select the text you want to revise.'); return; }
    if (selectedText.length > 12000) { setError('Select less than 12,000 characters.'); return; }
    const range = selection.rangeCount ? selection.getRangeAt(0).cloneRange() : null;
    setBusy(true); setError('');
    try {
      const response = await fetch('/api/rewrite', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ text: selectedText, instruction }) });
      const data = await response.json();
      if (!response.ok) throw new Error(data.error || 'AI revision unavailable.');
      if (!range || !editor.current?.contains(range.commonAncestorContainer)) throw new Error('Selection changed. Select the text again.');
      editor.current.focus(); const live = window.getSelection(); live.removeAllRanges(); live.addRange(range);
      document.execCommand('insertText', false, String(data.text || ''));
      saveSnapshot(editor.current.innerHTML); onEditorInput();
    } catch (e) { setError(e.message || 'Could not revise the selected text.'); }
    finally { setBusy(false); }
  }

  async function reviseWholeDocument() {
    const text = textOf(editor.current?.innerHTML || '').trim();
    if (!text) { setError('The document is empty.'); return; }
    if (text.length > 12000) { setError('The whole document is too long. Revise selected passages instead.'); return; }
    setBusy(true); setError('');
    try {
      const response = await fetch('/api/rewrite', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ text, instruction }) });
      const data = await response.json();
      if (!response.ok) throw new Error(data.error || 'AI revision unavailable.');
      const revised = String(data.text || '').trim();
      if (!revised) throw new Error('The AI returned an empty revision.');
      editor.current.innerHTML = revised.split(/\n{2,}/).map(part => `<p>${part.replace(/\n/g, '<br>')}</p>`).join('');
      saveSnapshot(editor.current.innerHTML); onEditorInput(); setMessage('Whole document revised. Review it before downloading.');
    } catch (e) { setError(e.message || 'Could not revise the whole document.'); }
    finally { setBusy(false); }
  }

  async function downloadDocx() {
    clearTimeout(historyTimer.current); setBusy(true); setError('');
    try {
      const doc = new Document({ numbering: { config: [{ reference: 'numbered-list', levels: [{ level: 0, format: 'decimal', text: '%1.', alignment: AlignmentType.START }] }] }, sections: [{ properties: {}, children: htmlToParagraphs(editor.current?.innerHTML || '') }] });
      const blob = await Packer.toBlob(doc); const url = URL.createObjectURL(blob);
      const link = document.createElement('a'); link.href = url;
      link.download = `${(docName || 'edited-document').replace(/[\\/:*?"<>|]/g, '-').trim() || 'edited-document'}.docx`;
      document.body.appendChild(link); link.click(); link.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    } catch { setError('Could not create the DOCX.'); }
    finally { setBusy(false); }
  }

  function newDocument() { setDocName(''); setMessage(''); setError(''); resetDocument(''); }
  function dropFile(event) { event.prevent(event); openDocx(event.dataTransfer.files?.[0]); }

  return <main className="page-shell">
    <header className="topbar"><a className="brand" href="/" aria-label="Coursework Editor home"><span className="brand-mark">W</span><span>Coursework<span className="brand-light">Editor</span></span></a><span className="privacy"><span className="privacy-dot" /> Private editing</span></header>
    <section className="workspace">
      <div className="intro"><div className="eyebrow">YOUR DOCUMENT, YOUR WAY</div><h1>Make it <span>your own.</span></h1><p>Upload, edit, revise, and download a Word document.</p></div>
      {!docName ? <div className="upload-card" onDragOver={event => event.preventDefault()} onDrop={dropFile}><div className="upload-icon">↑</div><h2>Start with a Word document</h2><p>Drag and drop a .docx file or browse your device.</p><button className="button button-primary" onClick={() => fileInput.current?.click()} disabled={busy}>{busy ? 'Opening…' : 'Choose a DOCX file'}</button><input ref={fileInput} className="sr-only" type="file" accept=".docx" onChange={event => openDocx(event.target.files?.[0])} /></div> :
      <section className="editor-card" aria-label="Document editor">
        <div className="editor-toolbar">
          <div className="document-name"><span className="doc-icon">DOC</span><span title={`${docName}.docx`}>{docName}.docx</span></div>
          <div className="toolbar-actions"><button className="button button-secondary" onClick={() => moveHistory(-1)} disabled={position <= 0 || busy}>↶ Undo</button><button className="button button-secondary" onClick={() => moveHistory(1)} disabled={position >= historyCount - 1 || busy}>↷ Redo</button><button className={`button history-button ${showHistory ? 'active' : ''}`} onClick={() => setShowHistory(value => !value)}>History <b>{historyCount}</b></button><button className="button button-secondary" onClick={newDocument}>New</button></div>
        </div>
        {showHistory && <div className="history-panel"><div className="history-heading"><strong>Version history</strong><span>{historyCount} snapshots · current: {position + 1}</span></div><div className="history-list">{history.current.map((snapshot, index) => <button type="button" key={`${index}-${snapshot.length}`} className={index === position ? 'history-item current' : 'history-item'} onClick={() => openHistorySnapshot(index)}><span>{index === 0 ? 'Opened document' : `Edit ${index}`}</span><small>{index === position ? 'Current version' : `${Math.max(1, textOf(snapshot).trim().split(/\s+/).filter(Boolean).length)} words`}</small></button>)}</div></div>}
        <div className="format-toolbar"><button type="button" onMouseDown={e => e.preventDefault()} onClick={() => applyFormat('bold')}><b>B</b></button><button type="button" onMouseDown={e => e.preventDefault()} onClick={() => applyFormat('italic')}><i>I</i></button><button type="button" onMouseDown={e => e.preventDefault()} onClick={() => applyFormat('underline')}><u>U</u></button><select aria-label="Paragraph style" defaultValue="p" onChange={e => applyFormat('formatBlock', e.target.value)}><option value="p">Paragraph</option><option value="h1">Heading 1</option><option value="h2">Heading 2</option><option value="h3">Heading 3</option><option value="blockquote">Quote</option></select><button type="button" onMouseDown={e => e.preventDefault()} onClick={() => applyFormat('insertUnorderedList')}>• List</button><button type="button" onMouseDown={e => e.preventDefault()} onClick={() => applyFormat('insertOrderedList')}>1. List</button></div>
        <div ref={editor} className="rich-editor" contentEditable suppressContentEditableWarning role="textbox" aria-label="Document text" aria-multiline="true" onInput={onEditorInput} />
        <div className="ai-panel"><div className="ai-copy"><strong>AI writing assistant</strong><span>Revise selected text or the whole document.</span></div><div className="ai-controls"><select value={instruction} onChange={e => setInstruction(e.target.value)}><option>Improve clarity</option><option>Fix grammar</option><option>Make more formal</option><option>Make more concise</option></select><button className="button button-ai" onClick={reviseSelection} disabled={busy}>Revise selection</button><button className="button button-ai" onClick={reviseWholeDocument} disabled={busy}>Revise whole document</button></div></div>
        <div className="editor-footer"><span>{words} words</span><button className="button button-primary" onClick={downloadDocx} disabled={busy}>Download DOCX</button></div>
      </section>}
      {(error || message) && <div className="notice" role="status">{error ? <><span className="notice-icon error-icon">!</span><span className="error-text">{error}</span></> : <><span className="notice-icon">✓</span><span>{message}</span></>}</div>}
    </section>
  </main>;
}

createRoot(document.getElementById('root')).render(<React.StrictMode><App /></React.StrictMode>);
