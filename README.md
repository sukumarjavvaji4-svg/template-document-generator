# Template Document Generator (VNR VJIET)

An easy web app that takes your Word (`.docx`) file—or combines **2 to 5 Word files** into one—and puts it neatly into the **VNR VJIET** One-Sided or Two-Sided template.

---

## Project Overview

Copying your report or lab record into a college Word template by hand usually messes up spacing, lists, page breaks, and borders. This tool does it for you automatically right in your browser.

Just choose **ONE-SIDED** or **TWO-SIDED**, upload your `.docx` file (or merge a few `.docx` files first), click **Generate Document**, and download your ready-to-use `Final.docx`.

---

## Demonstration

1. **Pick a layout** — Choose **ONE-SIDED** (normal single-sided pages) or **TWO-SIDED** (front-and-back / booklet layout).
2. **Upload your Word file (`.docx`)** — Drag and drop your file, or click **Browse Files**.
   - **Need to join multiple files first?** Click **Merge Data Documents →**, add **2 to 5 `.docx` files**, put them in order, click **Merge Documents**, and then click **Use as Data Document** (or **Preview** to check and download `MergedData.docx`).
3. **Click Generate Document** — Wait a few seconds while the app puts your content into the template and checks that the file is valid.
4. **Preview and download** — Click **Preview Document** to check how it looks, **Download DOCX** to save `Final.docx`, or **Download PDF** if you also want a PDF copy. You can also open **Validation Report** to see any warnings or click **Start Over** to try another file.

<img width="1600" height="757" alt="WhatsApp Image 2026-12-19 at 11 51 49" src="https://github.com/user-attachments/assets/7ce9d9b5-53be-4c12-9971-c21be6d89611" />


---

## Key Features

- **Ready-made VNR VJIET templates** — Comes with both **One-Sided** and **Two-Sided** layouts built in.
- **Works right in your browser** — Your `.docx` files are merged and placed into the template locally in your browser without needing to upload them to a server.
- **Merge multiple Word files** — Combine **2 to 5 `.docx` files** in the order you want into a single `MergedData.docx`.
- **Keeps your formatting** — Preserves headings, text spacing, lists, tables, images, and page breaks cleanly.
- **Built-in file check** — Checks the generated file before download so you do not end up with a broken Word document.
- **Preview & download options** — Preview pages on screen, download **`Final.docx`**, or export using **Download PDF**.
- **Light & Dark mode** — Switch themes anytime from the top bar.

---

## Technology Stack

- **Frontend:** React, TypeScript, Vite, Tailwind CSS, Lucide Icons
- **Word & Preview Tools:** JSZip, `@xmldom/xmldom`, `docx-preview`, `file-saver`, jsPDF, `html2canvas`
- **Optional PDF Export Helper:** Node.js, Express, LibreOffice (`pdf-service/`), and PowerShell with Microsoft Word on Windows (`convert_pdf.ps1`)
- **Hosting:** Vercel (`vercel.json`) / static hosting (`public/_redirects`)

---

## Project Structure

```text
├── public/
│   ├── _redirects               # Routing helper for static hosts
│   └── templates/               # Built-in One-Sided and Two-Sided .docx templates
├── pdf-service/                 # Optional server for PDF export (Express + LibreOffice)
├── src/
│   ├── components/              # Upload box, merge popup, preview, result & theme UI
│   ├── context/                 # Theme and toast notifications
│   ├── engine/                  # Core Word merging and checking logic
│   ├── services/                # Helper for PDF export & browser fallback
│   ├── App.tsx                  # Main 2-step Upload → Generate screen
│   └── utils.ts                 # File size, ID, and .docx checks
├── convert_pdf.ps1              # Windows Word helper for local PDF export
├── package.json
├── vercel.json                  # Hosting and API rewrite setup
└── vite.config.ts               # Vite setup and local PDF export route
```

---

## Installation and Setup

Make sure you have **Node.js** and **npm** installed first.

```bash
# 1. Download the project
git clone https://github.com/sukumarjavvaji4-svg/template-document-generator.git
cd template-document-generator

# 2. Install packages
npm install

# 3. Start the app
npm run dev
```

Now open http://localhost:5174/ in your browser.

### Other Useful Commands

- `npm run build` — Creates the production build inside `dist/`
- `npm run preview` — Lets you test the production build locally

### Optional: Running the PDF Export Service

You don't need this to generate `Final.docx`. It's only for higher-quality **Download PDF** and **Preview Document** output (otherwise, the app falls back to previewing/exporting in your browser).

```bash
cd pdf-service
docker build -t template-pdf-service .
docker run -p 3000:3000 template-pdf-service
```

On Windows, running `npm run dev` can also use LibreOffice or Microsoft Word (via `convert_pdf.ps1`) if installed.

---

## Environment Variables

You **do not** need any `.env` file or API keys to run this app.

- **Frontend:** Uses Vite's built-in `BASE_URL` (defaults to `/`) to find the template files.
- **Optional `pdf-service/`:** Uses `PORT` (defaults to `3000`) if you want to run it on a different port.

---

## Challenges and Solutions

- **Combining multiple Word files caused clashes:** When merging files together, styles, lists, and images can share the same internal IDs and break the document. We rename those IDs automatically for each file and check for missing images or lost content before finishing.
- **Words sticking together after merging:** Joining Word content sometimes drops spaces between words. We mark text spaces to be kept intact so words stay properly separated.
- **Page breaks disappearing:** Section breaks inside uploaded files don't always carry over cleanly into a new template. We turn those breaks into simple page breaks so pages stay in the right place.
- **Multi-page PDF exports getting squashed or timing out:** In the browser, tall pages are split into proper A4-sized pages so nothing looks squeezed. On the live site, PDF export calls the dedicated LibreOffice service directly to avoid short proxy timeouts, and falls back to the browser if offline.
- **Word staying open in the background on Windows:** After local PDF export, `convert_pdf.ps1` closes the document and quits Word properly so extra background processes aren't left running.

---

## Future Enhancements

- Add on-screen settings for page limits, font sizes, and image sizing (using the existing `ConfigureStage.tsx` screen).
- Let users upload their own custom `.docx` templates.
- Add a direct **Download** button for `MergedData.docx` right inside the merge popup.
- Make the PDF export service link easy to change with an environment variable.
- Add automated tests to catch formatting bugs early.

---

## Contributors

- Venkata Naga Sai Sukumar
- Daniel Finny
