# Forma

Forma is a browser based file utility app. Uploaded file contents remain in the active browser tab and are processed locally; this project has no database, storage service, upload API, or background worker.

**Copyright © 2026 Osborne Ferds. All rights reserved.** No license is granted to copy, modify, or redistribute this project.

## Run locally

Requires Node.js 20.19+ or 22.12+.

```sh
npm install
npm run dev
```

Create a production bundle with `npm run build`; preview it with `npm run preview`.

## Working features

- Convert, crop, flip, apply grayscale/sepia/contrast, compress to an approximate target size, add colored padding, or remove image metadata. Images can also be proportionally resized and rotated.
- Convert one or more images into a PDF.
- Merge multiple PDFs, rotate all pages, extract or delete selected pages, reorder every page, add a text watermark or page numbers, split into separate PDFs in a ZIP, or render selected PDF pages to JPG/PNG in a ZIP.
- Convert CSV tables into a paginated PDF.
- Convert plain text files into a basic letter-size PDF.
- Convert Markdown headings, lists, blockquotes, and fenced code into a letter-size PDF.
- Convert XLSX workbook sheets into paginated PDF tables.
- Convert DOCX paragraphs and tables, PowerPoint slide text, local HTML, JSON, and EPUB chapter text into PDFs. These converters preserve readable text and basic table structure, not complex original layout, fonts, images, charts, or slide artwork.
- Convert an HTML webpage URL to a text-focused PDF when the site allows the browser to read it. Cross-origin restrictions can block this conversion.
- Add a blank PDF page, fit pages to Letter/A4/custom dimensions, draw page borders, add headers/footers, rotate selected pages, or create PDF contact sheets.
- Add a drawn or uploaded signature, place a logo, annotate pages with text/highlights/shapes, or visually cover page areas. Visual covers do not securely remove underlying content.
- Extract selectable PDF text to TXT and supported embedded PDF images to a ZIP.
- Create image contact sheets and collages, circular image crops, QR-code PNGs, favicon sets, and social images; convert SVG files to PNG at chosen dimensions.
- Drag and drop, 25 MB per-file limit, result download, and friendly conversion errors.

The app uses the browser Canvas API for images, pdf-lib for PDF creation and edits, PDF.js for PDF rendering and extraction, JSZip for bundled exports and office file parsing, and qrcode for QR generation. PDF compression and encryption, full-fidelity Office layout conversion, OCR, password protection, malware scanning, a backend, accounts, and cloud sync are not implemented. Browser format support and available memory can affect image conversion. Target image size is approximate and can fail when the selected format cannot reach it. Scanned PDFs may have no selectable text, and unusual PDF image encodings may not extract. Some encrypted, malformed, or complex PDFs may fail to open.

## Privacy and security

Files are not sent to a server by the app. Processing is local to the browser tab; generated output is offered as a download only after conversion. The 25 MB size check is a usability guard, not a substitute for server-side validation. As this is a client-only app, it does not implement server rate limits, malware scanning, or isolated conversion workers.

## Deployment

Build the static site with `npm run build` and deploy the contents of `dist/` to any static web host. No database, storage bucket, or environment variables are required. Serve it over HTTPS in production.

