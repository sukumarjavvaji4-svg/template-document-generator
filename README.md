# Template Document Generator (VNR VJIET)

Format any Microsoft Word (`.docx`) document—or combine **2 to 5 `.docx` files** into one—inside the official **VNR VJIET** One-Sided or Two-Sided layout and download a ready-to-use `Final.docx`.

> **Simple goal:** Choose a layout, upload your `.docx` file, click **Generate Document**, and download your formatted Word file.

---

## What It Does

- **Official VNR VJIET Layouts** — Choose between **ONE-SIDED** (`vnrvjiet-onesided.docx`) and **TWO-SIDED** (`vnrvjiet-twosided.docx`) templates.
- **Word (`.docx`) Processing in Your Browser** — Upload your `.docx` file, and the app inserts your content into the selected template using XML-based OOXML merging (preserving text spacing, styles, numbering, lists, tables, images, and page breaks).
- **Merge Multiple `.docx` Files** — Combine **2 to 5 `.docx` documents** in sequence into a single `MergedData.docx`. Reorder files, preview individual documents or the merged result, download from the preview modal, or click **Use as Data Document** to generate directly.
- **Preview & Export** — View a paginated A4 **Preview Document** modal, download your editable **`Final.docx`**, or use **Download PDF** for a PDF copy.
- **Built-in Validation Report** — Automatically checks XML syntax, relationships, styles, numbering, headers/footers, media, and required `.docx` package parts before letting you download.
- **Light & Dark Mode** — Switch themes from the top header bar.

---

## How to Use (Step-by-Step)

1. **Choose Layout**  
   Pick **ONE-SIDED** (standard single-sided document) or **TWO-SIDED** (front & back / booklet document).

2. **Upload Your Word Document (`.docx`)**
   - Drag and drop a `.docx` file into the upload area, or click **Browse Files**.
   - **Have multiple Word files?** Click **Merge Data Documents →**, upload **2 to 5 `.docx` files**, arrange their order, click **Merge Documents**, and then click **Use as Data Document** (or **Preview** to inspect/download `MergedData.docx`).

3. **Click Generate Document**  
   The app reads your template and `.docx` content, resolves style/numbering/image ID conflicts, validates the package, and builds `Final.docx`.

4. **Preview & Download**
   - Click **Preview Document** to check the paginated layout.
   - Click **Download DOCX** to save `Final.docx` (open in Microsoft Word for the exact final appearance).
   - Click **Download PDF** if you also need a PDF export.
   - Expand **Validation Report** or **Constraint Strategy Log** to inspect checks and processing notes, or use **Edit Constraints** / **Start Over** to regenerate.

---

## Run Locally (For Developers)

### Prerequisites

- **Node.js** and **npm** (required)
- **Optional (only for server-assisted `Download PDF` / preview rendering):** LibreOffice or Microsoft Word on Windows (via `convert_pdf.ps1`)

### Setup

```bash
git clone https://github.com/sukumarjavvaji4-svg/template-document-generator.git
cd template-document-generator
npm install
npm run dev
```

Open http://localhost:5174/ in your browser.

### Available Scripts

| Command | Description |
| :--- | :--- |
| `npm run dev` | Start the Vite dev server on port `5174` |
| `npm run build` | Type-check with TypeScript and build the production bundle in `dist/` |
| `npm run preview` | Preview the production build locally |

### Optional Export Microservice (`pdf-service/`)

The repository also includes a standalone Node + LibreOffice Express service (`pdf-service/`) used by the **Download PDF** and high-fidelity **Preview Document** buttons:

- `POST /api/convert-pdf` — Accepts a raw `.docx` payload (`application/octet-stream`, up to `50mb`) and returns a rendered copy via headless LibreOffice.
- `GET /health` — Health check returning `{ "status": "ok" }`.

When running locally without that service, Vite tries local LibreOffice or `convert_pdf.ps1` (Windows Word COM), and if neither is available, preview/export falls back to browser rendering (`docx-preview`, `jsPDF`, and `html2canvas`). Core `.docx` merging and generation always run entirely inside the browser.

```bash
cd pdf-service
docker build -t template-pdf-service .
docker run -p 3000:3000 template-pdf-service
```

---

## How the `.docx` Engine Works

When you click **Generate Document**, `src/engine/pipeline.ts` runs an **8-stage deterministic pipeline**:

| Stage | Module | Responsibility |
| :---: | :--- | :--- |
| 1 | `ArchiveParser` | Reads template and data `.docx` ZIP archives into structured XML parts |
| 2 | `TemplateAnalyzer` | Extracts template layout, headers, footers, sections, and styles (read-only) |
| 3 | `ContentExtractor` | Extracts body content, converts internal `<w:sectPr>` breaks into page breaks, and preserves text spacing (`xml:space="preserve"`) |
| 4 | `ConstraintEngine` | Evaluates page/font/image constraints and estimates page count (advisory) |
| 5 | `MergePlanner` | Plans collision-free ID remappings for styles, numbering, relationships, and media |
| 6 | `MergeEngine` | Performs string-level XML injection into the template body while preserving namespace bindings, styles, numbering, and spacing |
| 7 | `OOXMLValidator` | Checks XML syntax, relationships, style/numbering/header/footer/media references, and required package parts |
| 8 | `PackageBuilder` | Builds the final `Final.docx` ZIP package and verifies all relationship targets exist |

When merging multiple files first, **`DataDocMerger`** (`src/engine/modules/DataDocMerger.ts`) independently remaps style IDs, numbering IDs, relationship IDs (`rId`), and media paths across **2 to 5 `.docx` files**, inserts page breaks between documents, and checks structural preservation and relationships before producing `MergedData.docx`.

---

## Project Structure

```text
├── public/
│   ├── _redirects                  # SPA fallback rule for static hosts
│   └── templates/
│       ├── vnrvjiet-onesided.docx  # One-sided VNR VJIET template
│       └── vnrvjiet-twosided.docx  # Two-sided VNR VJIET template
├── pdf-service/
│   ├── Dockerfile                  # Node 20 + LibreOffice container image
│   ├── package.json
│   └── server.js                   # Express service for optional /api/convert-pdf export
├── src/
│   ├── components/                 # Upload cards, merge modal, preview, result & theme UI
│   ├── context/                    # Theme and toast providers
│   ├── engine/
│   │   ├── modules/                # 8-stage OOXML pipeline & DataDocMerger
│   │   ├── utils/                  # OOXML and XML helpers
│   │   ├── pipeline.ts
│   │   └── types.ts
│   ├── services/
│   │   └── pdfConverter.ts         # Optional /api/convert-pdf export + browser fallback
│   ├── App.tsx
│   └── utils.ts
├── convert_pdf.ps1                 # Windows Microsoft Word COM export helper (local dev)
├── vercel.json                     # Vercel rewrites (/api/convert-pdf and SPA fallback)
└── vite.config.ts                  # Vite configuration + local /api/convert-pdf middleware
```

---

## Customizing Templates & Deployment

- **Change Templates:** Replace `public/templates/vnrvjiet-onesided.docx` or `public/templates/vnrvjiet-twosided.docx` with your updated `.docx` template files.
- **Deploy Frontend:** Run `npm run build` and deploy `dist/` to Vercel (`vercel.json` handles SPA routing and `/api/convert-pdf` rewrites) or another static host (`public/_redirects` is included for Netlify-style SPA routing).
- **Deploy Optional Export Service:** Deploy `pdf-service/` using its `Dockerfile` (e.g., on Render) and update the service URL in `vercel.json` and `src/services/pdfConverter.ts` if hosted elsewhere.

---

## Tech Stack

- **Frontend:** React 19, TypeScript, Vite 8, Tailwind CSS v4, `lucide-react`
- **OOXML & Browser Utilities:** `JSZip`, `@xmldom/xmldom`, `docx-preview`, `file-saver`, `jsPDF`, `html2canvas`
- **Optional Export Service:** Express, LibreOffice (`pdf-service/`), PowerShell Word COM (`convert_pdf.ps1`)

---

## Troubleshooting

- **Unsupported file format:** Upload a valid `.docx` file. If your file is in another format, open it in Microsoft Word or Google Docs and save/export it as `.docx` first.
- **Preview looks slightly different from Microsoft Word:** If the local/cloud rendering service is unavailable, the preview falls back to `docx-preview` in the browser. Download **`Final.docx`** and open it in Microsoft Word to see the exact final formatting.
- **Validation warnings appear:** Warnings do not stop you from downloading `Final.docx`—expand **Validation Report** to inspect them. Critical errors block the download to prevent broken Word files.
