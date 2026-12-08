# Coursework Editor

A small browser-based DOCX text editor. It extracts text from a `.docx` file, lets you edit it, and creates a downloadable `.docx` document.

## Run locally

```bash
npm install
npm run dev
```

Open the local URL printed by Vite. To create a production build, run `npm run build`.

## Use

1. Choose or drag in a `.docx` file (up to 20 MB).
2. Edit the extracted text in the editor.
3. Select **Download DOCX** to save the edited document.

Files are read and processed in the browser; this app does not upload documents to a server. This is text-focused editing: the exported document contains the edited text and basic paragraph spacing, not the original Word formatting, images, tables, comments, or tracked changes. Supported input is `.docx`, not legacy `.doc` files.
