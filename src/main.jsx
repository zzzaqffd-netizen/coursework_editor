import React, { useEffect, useRef, useState } from 'react';
import { createRoot } from 'react-dom/client';
import { AlignmentType, Document, HeadingLevel, Packer, Paragraph, TextRun } from 'docx';
import mammoth from 'mammoth';
import './styles.css';

const MAX_FILE_SIZE = 20 * 1024 * 1024;
const MAX_HISTORY = 40;
const headingLevels = { H1: HeadingLevel.HEADING_1, H2: HeadingLevel.HEADING_2, H3: HeadingLevel.HEADING_3 };

function inlineRuns(node, inherited = {}) {
  const runs = [];
  for (const child of node.childNodes) {
    if (child.nodeType === Node.TEXT_NODE) {
      if (child.nodeValue) runs.push(new TextRun({ text: child.nodeValue, ...inherited }));
      continue;
    }
    if (child.nodeType !== Node.ELEMENT_NODE) continue;
    const tag = child.tagName.toLowerCase();
    const style = {
      ...inherited,
      ...(tag === 'strong' || tag === 'b' ? { bold: true } : {}),
      ...(tag === 'em' || tag === 'i' ? { italics: true } : {}),
      ...(tag === 'u' ? { underline: {} } : {}),
      ...(tag === 's' || tag === 'del' ? { strike: true } : {}),
    };
    if (tag === 'br') runs.push(new TextRun({ break: 1 }));
    else runs.push(...inlineRuns(child, style));
  }
  return runs;
}

function paragraphsFromHtml(html) {
  const parsed = new DOMParser().parseFromString(html, 'text/html');
  const blocks = [];
  function visit(parent, listDepth = 0) {
    for (const element of parent.children) {
      const tag = element.tagName.toUpperCase();
      if (tag === 'UL' || tag === 'OL') {
        for (const item of element.children) {
          if (item.tagName !== 'LI') continue;
          blocks.push(new Paragraph({ children: inlineRuns(item), bullet: tag === 'UL' ? { indent: 360 * (listDepth + 1) } : undefined, numbering: tag === 'OL' ? { reference: 'numbered-list', level: listDepth } : undefined, spacing: { after: 100 } }));
          for (const nested of item.querySelectorAll(':scope > ul, :scope > ol')) visit({ children: [nested] }, listDepth + 1);
        }
      } else if (['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'BLOCKQUOTE'].includes(tag)) {
        const props = { children: inlineRuns(element), spacing: { after: 160 } };
        if (headingLevels[tag]) props.heading = headingLevels[tag];
        if (tag === 'BLOCKQUOTE') props.indent = { left: 360 };
        blocks.push(new Paragraph(props));
        visit(element, listDepth);
      } else if (tag === 'TABLE') {
        for (const row of element.querySelectorAll('tr')) {
          const cells = [...row.querySelectorAll('th, td')].map((cell) => cell.textContent.trim()).join('    |    ');
          blocks.push(new Paragraph({ children: [new TextRun({ text: cells, bold: row.querySelector('th') !== null })], spacing: { after: 100 } }));
        }
      } else if (tag === 'IMG') {
        // Mammoth can expose image alt text; binary images aren't preserved by this text-focused export.
        if (element.alt) blocks.push(new Paragraph({ children: [new TextRun({ text: `[Image: ${element.alt}]`, italics: true })] }));
      } else if (element.textContent.trim()) {
        blocks.push(new Paragraph({ children: inlineRuns(element), spacing: { after: 160 } }));
      }
    }
  }
  visit(parsed.body);
  return blocks.length ? blocks : [new Paragraph('')];
}

function App() {
  const fileInput = useRef(null);
  const editorRef = useRef(null);
  const historyRef = useRef(['']);
  const historyIndexRef = useRef(0);
  const historyTimer = useRef(null);
  const savedSelection = useRef(null);
  const [fileName, setFileName] = useState('');
  const [renderHtml, setRenderHtml] = useState('');
  const [historyIndex, setHistoryIndex] = useState(0);
  const [historySize, setHistorySize] = useState(1);
  const [wordCount, setWordCount] = useState(0);
  const [message, setMessage] = useState('');
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);
  const [aiAction, setAiAction] = useState('Improve clarity');

  useEffect(() => {
    if (editorRef.current) editorRef.current.innerHTML = renderHtml;
  }, [renderHtml]);

  function updateHistory(html) {
    const current = historyRef.current[historyIndexRef.current];
    if (html === current) return;
    const next = historyRef.current.slice(0, historyIndexRef.current + 1);
    next.push(html);
    if (next.length > MAX_HISTORY) next.shift();
    historyRef.current = next;
    historyIndexRef.current = next.length - 1;
    setHistoryIndex(historyIndexRef.current);
    setHistorySize(next.length);
  }

  function resetHistory(html) {
    clearTimeout(historyTimer.current);
    historyRef.current = [html];
    historyIndexRef.current = 0;
    setHistoryIndex(0);
    setHistorySize(1);
    setRenderHtml(html);
    setWordCount(plainText(html).trim().split(/\s+/).filter(Boolean).length);
  }

  function plainText(html) {
    const doc = new DOMParser().parseFromString(html, 'text/html');
    return doc.body.innerText || doc.body.textContent || '';
  }

  function onEditorInput() {
    const html = editorRef.current?.innerHTML || '';
    setWordCount(plainText(html).trim().split(/\s+/).filter(Boolean).length);
    clearTimeout(historyTimer.current);
    historyTimer.current = setTimeout(() => updateHistory(html), 500);
  }

  async function loadFile(file) {
    setError(''); setMessage('');
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.docx')) { setError('Please choose a .docx file.'); return; }
    if (file.size > MAX_FILE_SIZE) { setError('That file is over 20 MB. Choose a smaller DOCX file.'); return; }
    setBusy(true);
    try {
      const { value, messages } = await mammoth.convertToHtml({ arrayBuffer: await file.arrayBuffer() });
      resetHistory(value);
      setFileName(file.name.replace(/\.docx$/i, '') || 'document');
      setMessage(messages.length ? 'Opened. Some unsupported Word elements may not display exactly as in the original.' : 'Document opened. Your file stays in this browser.');
    } catch {
      setError('We couldn’t read that document. Make sure it is a valid, unprotected DOCX file.');
    } finally {
      setBusy(false);
      if (fileInput.current) fileInput.current.value = '';
    }
  }

  function applyFormat(command, value = null) {
    editorRef.current?.focus();
    document.execCommand(command, false, value);
    onEditorInput();
  }

  function changeHistory(direction) {
    clearTimeout(historyTimer.current);
    const currentHtml = editorRef.current?.innerHTML;
    if (currentHtml && currentHtml !== historyRef.current[historyIndexRef.current]) updateHistory(currentHtml);
    const nextIndex = historyIndexRef.current + direction;
    if (nextIndex < 0 || nextIndex >= historyRef.current.length) return;
    historyIndexRef.current = nextIndex;
    setHistoryIndex(nextIndex);
    setRenderHtml(historyRef.current[nextIndex]);
    setWordCount(plainText(historyRef.current[nextIndex]).trim().split(/\s+/).filter(Boolean).length);
  }

  function rememberSelection() {
    const selection = window.getSelection();
    if (selection?.rangeCount && editorRef.current?.contains(selection.anchorNode)) savedSelection.current = selection.getRangeAt(0).cloneRange();
  }

  async function rewriteSelection() {
    const selected = window.getSelection()?.toString().trim();
    if (!selected) { setError('Select the passage you want help revising first.'); return; }
    if (selected.length > 12000) { setError('Select a shorter passage (up to 12,000 characters).'); return; }
    clearTimeout(historyTimer.current);
    const selection = window.getSelection();
    savedSelection.current = selection?.rangeCount ? selection.getRangeAt(0).cloneRange() : null;
    setError(''); setMessage(''); setBusy(true);
    try {
      const response = await fetch('/api/rewrite', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ text: selected, instruction: aiAction }),
      });
      const result = await response.json();
      if (!response.ok) throw new Error(result.error || 'The writing assistant is unavailable.');
      const revised = String(result.text || '').trim();
      if (!revised) throw new Error('The writing assistant returned an empty suggestion.');
      const range = savedSelection.current;
      if (!range || !editorRef.current?.contains(range.commonAncestorContainer)) throw new Error('Your selection changed. Select the passage again and retry.');
      editorRef.current.focus();
      const liveSelection = window.getSelection(); liveSelection.removeAllRanges(); liveSelection.addRange(range);
      document.execCommand('insertText', false, revised);
      const nextHtml = editorRef.current.innerHTML;
      updateHistory(nextHtml);
      onEditorInput();
      setMessage('Revision applied. Review the wording and verify facts and citations before using it.');
    } catch (e) {
      setError(e.message || 'Could not revise that passage. Please try again.');
    } finally { setBusy(false); }
  }

  async function downloadDocx() {
    clearTimeout(historyTimer.current);
    if (editorRef.current) updateHistory(editorRef.current.innerHTML);
    setError(''); setMessage(''); setBusy(true);
    try {
      const doc = new Document({
        numbering: { config: [{ reference: 'numbered-list', levels: [{ level: 0, format: 'decimal', text: '%1.', alignment: AlignmentType.START, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] }] },
        sections: [{ properties: {}, children: paragraphsFromHtml(editorRef.current?.innerHTML || '') }],
      });
      const blob = await Packer.toBlob(doc);
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a'); link.href = url;
      link.download = `${(fileName || 'edited-document').replace(/[\\/:*?"<>|]/g, '-').trim() || 'edited-document'}.docx`;
      document.body.appendChild(link); link.click(); link.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      setMessage('Your formatted DOCX has been downloaded.');
    } catch {
      setError('The document could not be created. Please try again.');
    } finally { setBusy(false); }
  }

  function onDrop(event) { event.preventDefault(); loadFile(event.dataTransfer.files?.[0]); }
  function newDocument() {
    clearTimeout(historyTimer.current); setFileName(''); setError(''); setMessage(''); resetHistory('');
  }

  return (
    <main className="page-shell">
      <header className="topbar">
        <a className="brand" href="#" aria-label="Coursework Editor home"><span className="brand-mark" aria-hidden="true">W</span><span>Coursework<span className="brand-light">Editor</span></span></a>
        <span className="privacy"><span className="privacy-dot" /> Files stay on your device</span>
      </header>
      <section className="workspace">
        <div className="intro"><div className="eyebrow">YOUR DOCUMENT, YOUR WAY</div><h1>Make it <span>your own.</span></h1><p>Open a Word document, revise with an AI writing assistant, and save your work as a formatted DOCX.</p></div>
        {!fileName && <div className="upload-card" onDragOver={(e) => e.preventDefault()} onDrop={onDrop}>
          <div className="upload-icon" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none"><path d="M12 16V4m0 0L7.5 8.5M12 4l4.5 4.5M5 14.5v3A2.5 2.5 0 0 0 7.5 20h9a2.5 2.5 0 0 0 2.5-2.5v-3" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" /></svg></div>
          <h2>Start with a Word document</h2><p>Drag and drop your .docx file here, or browse your device.</p>
          <button className="button button-primary" onClick={() => fileInput.current?.click()} disabled={busy}>{busy ? 'Opening…' : 'Choose a DOCX file'}</button>
          <span className="file-hint">DOCX files up to 20 MB</span>
          <input ref={fileInput} className="sr-only" type="file" accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document" onChange={(e) => loadFile(e.target.files?.[0])} />
        </div>}
        {!!fileName && <section className="editor-card" aria-label="Document editor">
          <div className="editor-toolbar"><div className="document-name"><span className="doc-icon">DOC</span><span title={`${fileName}.docx`}>{fileName}.docx</span></div><div className="toolbar-actions"><button className="button button-secondary" onClick={() => changeHistory(-1)} disabled={historyIndex <= 0 || busy} aria-label="Undo">↶ Undo</button><button className="button button-secondary" onClick={() => changeHistory(1)} disabled={historyIndex >= historySize - 1 || busy} aria-label="Redo">↷ Redo</button><button className="button button-secondary" onClick={newDocument} disabled={busy}>New document</button></div></div>
          <div className="format-toolbar" aria-label="Text formatting">
            <button type="button" title="Bold" onMouseDown={(e) => e.preventDefault()} onClick={() => applyFormat('bold')}><strong>B</strong></button>
            <button type="button" title="Italic" onMouseDown={(e) => e.preventDefault()} onClick={() => applyFormat('italic')}><em>I</em></button>
            <button type="button" title="Underline" onMouseDown={(e) => e.preventDefault()} onClick={() => applyFormat('underline')}><u>U</u></button>
            <span className="toolbar-divider" />
            <select aria-label="Paragraph style" defaultValue="P" onMouseDown={rememberSelection} onChange={(e) => applyFormat('formatBlock', e.target.value)}><option value="P">Paragraph</option><option value="H1">Heading 1</option><option value="H2">Heading 2</option><option value="H3">Heading 3</option><option value="BLOCKQUOTE">Quote</option></select>
            <button type="button" title="Bulleted list" onMouseDown={(e) => e.preventDefault()} onClick={() => applyFormat('insertUnorderedList')}>• List</button>
            <button type="button" title="Numbered list" onMouseDown={(e) => e.preventDefault()} onClick={() => applyFormat('insertOrderedList')}>1. List</button>
          </div>
          <div className="editor-label">Edit and format your text. Select a passage to get an AI revision.</div>
          <div ref={editorRef} className="rich-editor" contentEditable suppressContentEditableWarning role="textbox" aria-label="Document text" aria-multiline="true" onInput={onEditorInput} onKeyUp={rememberSelection} onMouseUp={rememberSelection} />
          <div className="ai-panel"><div className="ai-copy"><strong>AI writing assistant</strong><span>Select a passage, then choose a revision style.</span></div><div className="ai-controls"><select value={aiAction} onChange={(e) => setAiAction(e.target.value)} aria-label="AI revision style"><option>Improve clarity</option><option>Fix grammar</option><option>Make more formal</option><option>Make more concise</option></select><button className="button button-ai" onClick={rewriteSelection} disabled={busy}>{busy ? 'Working…' : 'Revise selection'}</button></div></div>
          <div className="editor-footer"><span>{wordCount} words <span className="history-count">· {historySize} saved edit{historySize === 1 ? '' : 's'}</span></span><button className="button button-primary" onClick={downloadDocx} disabled={busy}><svg viewBox="0 0 24 24" fill="none" aria-hidden="true"><path d="M12 4v12m0 0 4.5-4.5M12 16l-4.5-4.5M5 17v2h14v-2" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" /></svg>{busy ? 'Preparing…' : 'Download DOCX'}</button></div>
        </section>}
        <div className="notice" role="status" aria-live="polite">{error ? <><span className="notice-icon error-icon">!</span><span className="error-text">{error}</span></> : message ? <><span className="notice-icon">✓</span><span>{message}</span></> : <><span className="notice-icon">✓</span><span>Your document is opened locally. Only selected text is sent to the configured AI service when you request a revision.</span></>}</div>
        <p className="format-note">Common headings, lists, and inline formatting are supported. Images and advanced Word layout may not be retained.</p>
      </section>
      <footer>Made for focused writing <span>·</span> Keep your sources and cite them clearly.</footer>
    </main>
  );
}

createRoot(document.getElementById('root')).render(<React.StrictMode><App /></React.StrictMode>);
