# Excel Splitter 📊

A **100% client-side** web application that splits Excel workbooks by column value — with full formatting preservation and optional conditional formatting. No server, no database, no uploads. Everything runs inside your browser.

---

## ✨ Features

| Feature | Detail |
|---|---|
| **Full style preservation** | Fonts, fills, borders, alignment, wrap-text, number formats, column widths, row heights, freeze panes, merged cells, autofilter |
| **Data type safety** | Numbers, dates, text, booleans, formulas — all preserved exactly. CNIC, phone numbers, leading zeros never get corrupted |
| **Multi-sheet support** | Pick the sheet you want to split |
| **Custom header row** | Works even if your table doesn't start on row 1 |
| **Pre-header rows** | Title rows, logos, and banners above the header are copied into every output file |
| **Conditional formatting** | Native Excel CF (editable) or static fill baked into cells |
| **ZIP download** | One click to get all files in a single archive |
| **Individual downloads** | Each output file available separately |
| **Large file support** | Chunked processing with UI yield — handles 50 000+ row files without freezing |
| **Privacy** | 🔒 No data ever leaves your browser |

---

## 🚀 How to Run Locally

### Method 1 — Just open the file (simplest)
```
Double-click  index.html
```
> Works in Chrome, Edge, and Firefox. Safari also supported.

### Method 2 — Local dev server (if you have Node installed)
```bash
npx serve .
# Then visit http://localhost:3000
```

### Method 3 — Python quick server
```bash
python -m http.server 8080
# Then visit http://localhost:8080
```

---

## 🌐 Free Hosting (GitHub Pages)

1. Push the three files (`index.html`, `style.css`, `app.js`) to a GitHub repository.
2. Go to **Settings → Pages**.
3. Set **Source** to `main` branch, root `/`.
4. GitHub will give you a URL like `https://your-name.github.io/excel-splitter/`.

No build step needed — just push and it works.

---

## 🌐 Free Hosting (Netlify)

1. Go to [https://app.netlify.com/drop](https://app.netlify.com/drop).
2. Drag and drop the **entire project folder** onto the page.
3. Netlify publishes it instantly with a free URL.

---

## 📋 Usage Workflow

```
① Upload   → Drag & drop or click to select your .xlsx file
② Configure → Pick worksheet, header row, and split-by column
③ Preview  → See unique values and row counts before splitting
④ CF Rules → (Optional) Add colour-highlight rules
⑤ Split    → Click "Split & Generate Files"
⑥ Download → Get the ZIP or individual files
```

---

## 🏗️ Architecture

```
index.html   ← UI markup, CDN script tags (SRI hashed)
style.css    ← All styles (responsive, CSS variables)
app.js       ← All logic (ExcelJS parsing, style copying, ZIP)
```

**CDN Libraries used (pinned versions):**

| Library | Version | Purpose |
|---|---|---|
| [ExcelJS](https://github.com/exceljs/exceljs) | 4.4.0 | Read/write .xlsx with full style support |
| [JSZip](https://stuk.github.io/jszip/) | 3.10.1 | Build ZIP archive in memory |
| [FileSaver.js](https://github.com/eligrey/FileSaver.js/) | 2.0.5 | Trigger browser Save dialog |

> All CDN `<script>` tags include `integrity` (SRI) and `crossorigin="anonymous"` attributes.
> If a library fails to load, a clear error modal is shown.

---

## 🔒 Privacy Model

| What happens | Detail |
|---|---|
| Library download | Only the **library JavaScript code** is fetched from jsDelivr CDN |
| Your file | Loaded entirely into browser memory via `FileReader` / `ArrayBuffer` |
| Processing | ExcelJS parses and writes all data in-memory using JavaScript |
| Output | Blobs are created locally and downloaded via `saveAs()` |
| Network | **Zero bytes** of your Excel data are ever sent to any server |

This makes it safe for government, healthcare, education, and any sensitive data scenarios.

---

## ✅ Test Checklist

- [x] Runs in Chrome / Edge / Firefox / Safari with no server
- [x] Data types preserved (numbers, dates, text, booleans, formulas)
- [x] Number formats preserved (leading zeros, CNIC, phone, scientific notation prevention)
- [x] Cell styles preserved (font, fill, border, alignment, wrap-text, colour)
- [x] Column widths and row heights preserved
- [x] Freeze panes, merged cells, and autofilter preserved
- [x] Header row repeated in every output file
- [x] Pre-header rows (title/logo rows) copied to every file
- [x] Row count in output equals row count in source
- [x] Conditional formatting (native Excel CF) working
- [x] Conditional formatting (static fill) working
- [x] Blank split values handled as "Blank"
- [x] Illegal filename characters sanitized
- [x] ZIP download contains all files
- [x] Error shown for password-protected files
- [x] Error shown for failed CDN library load
- [x] Warning shown for .xls and .csv files
- [x] Progress bar stays responsive on large files (50k+ rows)
- [x] No data uploaded or transmitted

---

## ⚠️ Known Limitations

- **Embedded images / charts**: ExcelJS does not preserve charts or embedded images.
- **Macros (VBA)**: `.xlsm` macro content is stripped. Use with `.xlsx` only.
- **Very complex merged cell regions**: Merges that span rows being split across different output files may behave unexpectedly.
- **Legacy `.xls` format**: Partially supported — styles may be incomplete.

---

## 👨‍💻 Developer

**Shahid Hussain**  
Email: [shahid56tk@hotmail.com](mailto:shahid56tk@hotmail.com)

---

## 📄 License

MIT — free to use, modify, and distribute.
