import React, { useRef, useState } from 'react';
import { createRoot } from 'react-dom/client';
import { Document, Packer, Paragraph, TextRun } from 'docx';
import mammoth from 'mammoth';
import './styles.css';

const MAX_FILE_SIZE = 20 * 1024 * 1024;

function App() {
  const fileInput = useRef(null);
  const [text, setText] = useState('');
  const [fileName, setFileName] = useState('');
  const [message, setMessage] = useState('');
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);

  async function loadFile(file) {
    setError('');
    setMessage('');
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.docx')) {
      setError('Please choose a .docx file.');
      return;
    }
    if (file.size > MAX_FILE_SIZE) {
      setError('That file is over 20 MB. Choose a smaller DOCX file.');
      return;
    }

    setBusy(true);
    try {
      const arrayBuffer = await file.arrayBuffer();
      const result = await mammoth.extractRawText({ arrayBuffer });
      setText(result.value);
      setFileName(file.name.replace(/\.docx$/i, '') || 'document');
      setMessage('Document opened. Your file stays in this browser.');
    } catch (e) {
      setError('We couldn’t read that document. Make sure it is a valid, unprotected DOCX file.');
    } finally {
      setBusy(false);
      if (fileInput.current) fileInput.current.value = '';
    }
  }

  async function downloadDocx() {
    setError('');
    setMessage('');
    setBusy(true);
    try {
      const paragraphs = text.split(/\r?\n/).map((line) => new Paragraph({
        children: [new TextRun(line || '')],
        spacing: { after: 160 },
      }));
      const doc = new Document({ sections: [{ properties: {}, children: paragraphs }] });
      const blob = await Packer.toBlob(doc);
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `${(fileName || 'edited-document').replace(/[\\/:*?"<>|]/g, '-').trim() || 'edited-document'}.docx`;
      document.body.appendChild(link);
      link.click();
      link.remove();
      URL.revokeObjectURL(url);
      setMessage('Your edited DOCX has been downloaded.');
    } catch (e) {
      setError('The document could not be created. Please try again.');
    } finally {
      setBusy(false);
    }
  }

  function onDrop(event) {
    event.preventDefault();
    loadFile(event.dataTransfer.files?.[0]);
  }

  return (
    <main className="page-shell">
      <header className="topbar">
        <a className="brand" href="#" aria-label="Coursework Editor home">
          <span className="brand-mark" aria-hidden="true">W</span>
          <span>Coursework<span className="brand-light">Editor</span></span>
        </a>
        <span className="privacy"><span className="privacy-dot" /> Files stay on your device</span>
      </header>

      <section className="workspace">
        <div className="intro">
          <div className="eyebrow">YOUR DOCUMENT, YOUR WAY</div>
          <h1>Make it <span>your own.</span></h1>
          <p>Open a Word document, edit the text, and save your finished work as a DOCX.</p>
        </div>

        {!fileName && (
          <div className="upload-card" onDragOver={(e) => e.preventDefault()} onDrop={onDrop}>
            <div className="upload-icon" aria-hidden="true">
              <svg viewBox="0 0 24 24" fill="none"><path d="M12 16V4m0 0L7.5 8.5M12 4l4.5 4.5M5 14.5v3A2.5 2.5 0 0 0 7.5 20h9a2.5 2.5 0 0 0 2.5-2.5v-3" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" /></svg>
            </div>
            <h2>Start with a Word document</h2>
            <p>Drag and drop your .docx file here, or browse your device.</p>
            <button className="button button-primary" onClick={() => fileInput.current?.click()} disabled={busy}>
              {busy ? 'Opening…' : 'Choose a DOCX file'}
            </button>
            <span className="file-hint">DOCX files up to 20 MB</span>
            <input ref={fileInput} className="sr-only" type="file" accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document" onChange={(e) => loadFile(e.target.files?.[0])} />
          </div>
        )}

        {fileName && (
          <section className="editor-card" aria-label="Document editor">
            <div className="editor-toolbar">
              <div className="document-name"><span className="doc-icon">DOC</span><span title={`${fileName}.docx`}>{fileName}.docx</span></div>
              <button className="button button-secondary" onClick={() => { setFileName(''); setText(''); setError(''); setMessage(''); }} disabled={busy}>New document</button>
            </div>
            <label className="editor-label" htmlFor="document-text">Edit your text</label>
            <textarea id="document-text" value={text} onChange={(e) => setText(e.target.value)} placeholder="Your document text will appear here…" spellCheck="true" />
            <div className="editor-footer">
              <span>{text.trim() ? text.trim().split(/\s+/).length : 0} words</span>
              <button className="button button-primary" onClick={downloadDocx} disabled={busy}>
                <svg viewBox="0 0 24 24" fill="none" aria-hidden="true"><path d="M12 4v12m0 0 4.5-4.5M12 16l-4.5-4.5M5 17v2h14v-2" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" /></svg>
                {busy ? 'Preparing…' : 'Download DOCX'}
              </button>
            </div>
            <input ref={fileInput} className="sr-only" type="file" accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document" onChange={(e) => loadFile(e.target.files?.[0])} />
          </section>
        )}

        <div className="notice" role="status" aria-live="polite">
          {error ? <><span className="notice-icon error-icon">!</span><span className="error-text">{error}</span></> : message ? <><span className="notice-icon">✓</span><span>{message}</span></> : <><span className="notice-icon">✓</span><span>Your document is processed locally and isn’t uploaded to a server.</span></>}
        </div>
        <p className="format-note">Text-focused editing. Downloaded files are standard .docx documents.</p>
      </section>
      <footer>Made for focused writing <span>·</span> Keep your sources and cite them clearly.</footer>
    </main>
  );
}

createRoot(document.getElementById('root')).render(<React.StrictMode><App /></React.StrictMode>);
