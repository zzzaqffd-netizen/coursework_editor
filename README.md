# Coursework Editor

A browser-based DOCX text editor with editable formatting, edit history, downloadable Word files, and an optional AI writing assistant.

## Run locally

```bash
npm install
OPENAI_API_KEY=your_key npm run dev
```

On Windows PowerShell, set the key first with `$env:OPENAI_API_KEY="your_key"`, then run `npm run dev`. The Vite app runs at the local address it prints, while the API runs on port 3001. AI revisions require a server-side OpenAI API key; the key is never sent to the browser. You can set `OPENAI_MODEL` to use another compatible chat-completions model. Without a configured key, document editing and download still work, and the assistant explains how to configure AI.

## Use

1. Choose or drag in a `.docx` file (up to 20 MB).
2. Edit the text in the rich-text editor; use the toolbar for bold, italic, underline, headings, quotes, and lists.
3. Select a passage and choose an AI writing goal to improve clarity, fix grammar, make it more formal, or make it more concise. Review suggestions and check factual claims and citations.
4. Use Undo/Redo to browse recent edit snapshots, then select **Download DOCX**.

Documents are parsed in the browser and are not uploaded to the app server. Only text you explicitly select for an AI revision is sent to the configured AI provider. Do not select sensitive text unless you are comfortable sending it to that provider. AI revisions are for improving writing, not disguising copied work or evading plagiarism checks.

## Formatting notes

The editor imports common paragraph and inline formatting through Mammoth and exports editable text with common headings, bold/italic/underline, quotes, and lists. Tables are flattened to readable text; images, page layout, exact fonts, headers/footers, comments, and tracked changes are not preserved. This is a text-focused editor, not a pixel-perfect Word round-trip tool.
