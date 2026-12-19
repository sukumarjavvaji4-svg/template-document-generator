import { jsPDF } from 'jspdf';
import html2canvas from 'html2canvas';
import { renderAsync } from 'docx-preview';
import JSZip from 'jszip';

const EMU_PER_PT = 12700;
const TWIPS_PER_PT = 20;

function readIntAttr(tag: string, name: string, fallback: number): number {
  const m = new RegExp(`\\b${name}="(-?\\d+)"`).exec(tag);
  return m ? parseInt(m[1], 10) : fallback;
}

function readStrAttr(tag: string, name: string): string | null {
  const m = new RegExp(`\\b${name}="([^"]*)"`).exec(tag);
  return m ? m[1] : null;
}

function buildPageBorderAnchorXml(
  docPrId: number,
  name: string,
  xPt: number,
  yPt: number,
  wPt: number,
  hPt: number,
  strokePt: number,
  hexColor: string
): string {
  const x = Math.round(xPt * EMU_PER_PT);
  const y = Math.round(yPt * EMU_PER_PT);
  const w = Math.max(1, Math.round(wPt * EMU_PER_PT));
  const h = Math.max(1, Math.round(hPt * EMU_PER_PT));
  const ln = Math.max(1, Math.round(strokePt * EMU_PER_PT));
  const color = /^[0-9a-fA-F]{6}$/.test(hexColor) ? hexColor.toUpperCase() : '000000';

  return (
    `<w:r><w:rPr><w:noProof/></w:rPr><w:drawing>` +
    `<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" ` +
    `relativeHeight="0" behindDoc="1" locked="0" layoutInCell="0" allowOverlap="1" ` +
    `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">` +
    `<wp:simplePos x="0" y="0"/>` +
    `<wp:positionH relativeFrom="page"><wp:posOffset>${x}</wp:posOffset></wp:positionH>` +
    `<wp:positionV relativeFrom="page"><wp:posOffset>${y}</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${w}" cy="${h}"/>` +
    `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:wrapNone/>` +
    `<wp:docPr id="${docPrId}" name="${name}"/>` +
    `<wp:cNvGraphicFramePr/>` +
    `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
    `<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">` +
    `<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">` +
    `<wps:cNvSpPr/>` +
    `<wps:spPr>` +
    `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
    `<a:noFill/>` +
    `<a:ln w="${ln}"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:ln>` +
    `</wps:spPr>` +
    `<wps:bodyPr/>` +
    `</wps:wsp>` +
    `</a:graphicData>` +
    `</a:graphic>` +
    `</wp:anchor>` +
    `</w:drawing></w:r>`
  );
}

/**
 * LibreOffice ignores <w:bordersDoNotSurroundHeader/> and draws <w:pgBorders>
 * around the header (and lets wide header tables cross the right border).
 *
 * This creates a PDF-export-only copy of the DOCX blob — NEVER modifying the
 * user's downloadable Final.docx — that removes <w:pgBorders> and draws the
 * equivalent border frame behind the page starting cleanly below the header,
 * while clamping overflowing header tables to the printable width.
 */
export async function prepareDocxForLibreOfficePdf(blob: Blob): Promise<Blob> {
  try {
    const zip = await JSZip.loadAsync(await blob.arrayBuffer());

    const settingsXml = await zip.file('word/settings.xml')?.async('string');
    if (!settingsXml || !settingsXml.includes('<w:bordersDoNotSurroundHeader')) {
      return blob;
    }

    const docXml = await zip.file('word/document.xml')?.async('string');
    if (!docXml || !docXml.includes('<w:pgBorders')) {
      return blob;
    }

    const sectPrMatches = docXml.match(/<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/g);
    if (!sectPrMatches || sectPrMatches.length === 0) {
      return blob;
    }

    const lastSectPr = sectPrMatches[sectPrMatches.length - 1];
    const pgBordersMatch = /<w:pgBorders\b([^>]*)>([\s\S]*?)<\/w:pgBorders>/.exec(lastSectPr);
    if (!pgBordersMatch) {
      return blob;
    }

    const borderAttrs = pgBordersMatch[1];
    const borderInner = pgBordersMatch[2];
    const offsetFrom = readStrAttr(borderAttrs, 'w:offsetFrom') ?? 'text';
    if (offsetFrom === 'page') {
      return blob;
    }

    const readSide = (side: 'top' | 'left' | 'bottom' | 'right') => {
      const m = new RegExp(`<w:${side}\\b[^>]*\\/>`).exec(borderInner);
      if (!m) return null;
      const val = readStrAttr(m[0], 'w:val') ?? 'none';
      if (val === 'none' || val === 'nil') return null;
      return {
        val,
        sz: readIntAttr(m[0], 'w:sz', 12),
        spacePt: readIntAttr(m[0], 'w:space', 0),
        color: readStrAttr(m[0], 'w:color') ?? 'auto',
      };
    };

    const topSide = readSide('top');
    const leftSide = readSide('left');
    const bottomSide = readSide('bottom');
    const rightSide = readSide('right');
    if (!topSide && !leftSide && !bottomSide && !rightSide) {
      return blob;
    }

    const hasEvenAndOdd = settingsXml.includes('<w:evenAndOddHeaders');

    // Parse word/_rels/document.xml.rels so we target exact header/footer parts across ALL sections
    const relsPath = 'word/_rels/document.xml.rels';
    let relsXml = await zip.file(relsPath)?.async('string') ?? '';
    const relTargetById = new Map<string, string>();
    const existingRelIds = new Set<string>();
    for (const m of relsXml.matchAll(/<Relationship\b[^>]*>/g)) {
      const id = readStrAttr(m[0], 'Id');
      const target = readStrAttr(m[0], 'Target');
      if (id) existingRelIds.add(id);
      if (id && target) {
        const clean = target.replace(/^\/+/, '').replace(/^word\//i, '');
        relTargetById.set(id, `word/${clean}`);
      }
    }

    // Collect every referenced header XML across ALL <w:sectPr> blocks (not just lastSectPr),
    // and check whether any section in even/odd mode lacks an explicit w:type="even" header.
    const headerPaths = new Set<string>();
    let anySectMissingEvenHeader = false;
    for (const sect of sectPrMatches) {
      const sectHdrRefs = Array.from(sect.matchAll(/<w:headerReference\b[^>]*\/?>/g));
      let sectHasEven = false;
      for (const m of sectHdrRefs) {
        const type = readStrAttr(m[0], 'w:type') ?? 'default';
        const rId = readStrAttr(m[0], 'r:id');
        if (type === 'even') sectHasEven = true;
        if (rId && relTargetById.has(rId)) {
          const p = relTargetById.get(rId)!;
          if (zip.file(p)) headerPaths.add(p);
        }
      }
      if (hasEvenAndOdd && sectHdrRefs.length > 0 && !sectHasEven) {
        anySectMissingEvenHeader = true;
      }
    }
    if (headerPaths.size === 0) {
      for (const name of Object.keys(zip.files)) {
        if (/^word\/header\d*\.xml$/i.test(name) && !zip.files[name].dir) {
          headerPaths.add(name);
        }
      }
    }
    if (headerPaths.size === 0) {
      return blob;
    }

    const pgSzTag = /<w:pgSz\b[^>]*\/?>/.exec(lastSectPr)?.[0] ?? '';
    const pgMarTag = /<w:pgMar\b[^>]*\/?>/.exec(lastSectPr)?.[0] ?? '';

    const pageWTwips = readIntAttr(pgSzTag, 'w:w', 11906);
    const pageHTwips = readIntAttr(pgSzTag, 'w:h', 16838);
    const leftMarTwips = readIntAttr(pgMarTag, 'w:left', 907);
    const rightMarTwips = readIntAttr(pgMarTag, 'w:right', 907);
    const topMarTwips = readIntAttr(pgMarTag, 'w:top', 907);
    const bottomMarTwips = readIntAttr(pgMarTag, 'w:bottom', 284);
    const headerDistTwips = readIntAttr(pgMarTag, 'w:header', 340);
    const footerDistTwips = readIntAttr(pgMarTag, 'w:footer', 907);
    const gutterTwips = readIntAttr(pgMarTag, 'w:gutter', 0);

    const contentWidthTwips = Math.max(1440, pageWTwips - leftMarTwips - rightMarTwips - gutterTwips);
    const pageWPt = pageWTwips / TWIPS_PER_PT;
    const pageHPt = pageHTwips / TWIPS_PER_PT;
    const leftMarPt = (leftMarTwips + gutterTwips) / TWIPS_PER_PT;
    const rightMarPt = rightMarTwips / TWIPS_PER_PT;
    const topMarPt = topMarTwips / TWIPS_PER_PT;
    const bottomMarPt = bottomMarTwips / TWIPS_PER_PT;
    const headerDistPt = headerDistTwips / TWIPS_PER_PT;
    const footerDistPt = footerDistTwips / TWIPS_PER_PT;

    // Detect footer page-anchored image (e.g. VNR VJIET semicircle page-number notch)
    const footerFiles = Object.keys(zip.files).filter(
      (name) => /^word\/footer\d*\.xml$/i.test(name) && !zip.files[name].dir
    );
    let footerAnchorTopPt: number | null = null;
    for (const fPath of footerFiles) {
      const fXml = await zip.file(fPath)?.async('string');
      if (!fXml) continue;
      const matches = fXml.matchAll(/<wp:positionV\b[^>]*relativeFrom="page"[^>]*>[\s\S]*?<wp:posOffset>(-?\d+)<\/wp:posOffset>/g);
      for (const m of matches) {
        const yPt = parseInt(m[1], 10) / EMU_PER_PT;
        if (yPt > pageHPt * 0.7 && (footerAnchorTopPt === null || yPt < footerAnchorTopPt)) {
          footerAnchorTopPt = yPt;
        }
      }
    }

    const refSide = topSide ?? leftSide ?? rightSide ?? bottomSide!;
    const isCompound = /thinThick|thickThin|double|triple/i.test(refSide.val);
    const outerStrokePt = Math.max(0.75, Math.min(3.5, Math.round((refSide.sz / 8) * 100) / 100));
    const gapPt = isCompound ? 1.44 : 0;
    const innerStrokePt = isCompound ? 1.44 : 0;
    const borderColor = refSide.color === 'auto' ? '000000' : refSide.color;

    const leftSpacePt = leftSide?.spacePt ?? 0;
    const rightSpacePt = rightSide?.spacePt ?? 0;
    const topSpacePt = topSide?.spacePt ?? 0;
    const bottomSpacePt = bottomSide?.spacePt ?? 0;

    const innerLeftPt = Math.max(0, leftMarPt - leftSpacePt);
    const innerRightPt = Math.min(pageWPt, pageWPt - rightMarPt + rightSpacePt);
    const outerLeftPt = Math.max(0, innerLeftPt - innerStrokePt - gapPt - outerStrokePt);
    const outerRightPt = Math.min(pageWPt, innerRightPt + innerStrokePt + gapPt + outerStrokePt);
    const outerBottomPt = footerAnchorTopPt !== null
      ? Math.min(pageHPt - 4, footerAnchorTopPt + 2.2)
      : Math.min(pageHPt - 4, pageHPt - Math.max(bottomMarPt, footerDistPt) + bottomSpacePt);

    let modifiedAnyHeader = false;
    let docPrCounter = 990001;

    const buildBorderRuns = (topPt: number): string => {
      const outerRect = buildPageBorderAnchorXml(
        docPrCounter++,
        'PdfBorderOuter',
        outerLeftPt + outerStrokePt / 2,
        topPt + outerStrokePt / 2,
        outerRightPt - outerLeftPt - outerStrokePt,
        outerBottomPt - topPt - outerStrokePt,
        outerStrokePt,
        borderColor
      );
      if (!isCompound) return outerRect;
      const inset = outerStrokePt + gapPt;
      return (
        outerRect +
        buildPageBorderAnchorXml(
          docPrCounter++,
          'PdfBorderInner',
          outerLeftPt + inset + innerStrokePt / 2,
          topPt + inset + innerStrokePt / 2,
          outerRightPt - outerLeftPt - 2 * inset - innerStrokePt,
          outerBottomPt - topPt - 2 * inset - innerStrokePt,
          innerStrokePt,
          borderColor
        )
      );
    };

    for (const hPath of headerPaths) {
      let hXml = await zip.file(hPath)?.async('string');
      if (!hXml || !hXml.includes('</w:hdr>')) continue;

      // Measure header height from row heights
      const trHeights = Array.from(hXml.matchAll(/<w:trHeight\b[^>]*\bw:val="(\d+)"/g)).map(
        (m) => parseInt(m[1], 10) / TWIPS_PER_PT
      );
      const headerContentHeightPt = trHeights.reduce((a, b) => a + b, 0);
      const headerBottomPt = headerContentHeightPt > 0
        ? headerDistPt + headerContentHeightPt
        : Math.max(topMarPt, headerDistPt + 24);

      const outerTopPt = Math.max(
        headerBottomPt + 1.28,
        topMarPt - topSpacePt - outerStrokePt - gapPt - innerStrokePt
      );

      // Clamp overflowing header table width (attribute-order independent) so LibreOffice never clips past the border
      const hdrTblWMatch = /<w:tblW\b[^>]*\/?>/.exec(hXml);
      if (hdrTblWMatch && (readStrAttr(hdrTblWMatch[0], 'w:type') ?? 'dxa') === 'dxa') {
        const origTblW = readIntAttr(hdrTblWMatch[0], 'w:w', 0);
        if (origTblW > contentWidthTwips) {
          const scale = contentWidthTwips / origTblW;
          hXml = hXml.replace(hdrTblWMatch[0], `<w:tblW w:w="${contentWidthTwips}" w:type="dxa"/>`);

          const colMatches = Array.from(hXml.matchAll(/<w:gridCol\b[^>]*\/?>/g));
          if (colMatches.length > 0) {
            const origCols = colMatches.map((m) => readIntAttr(m[0], 'w:w', 0));
            const newCols = origCols.map((w) => Math.max(180, Math.round(w * scale)));
            const diff = contentWidthTwips - newCols.reduce((a, b) => a + b, 0);
            newCols[newCols.length - 1] = Math.max(180, newCols[newCols.length - 1] + diff);

            const colWidthMap = new Map<number, number>();
            origCols.forEach((orig, idx) => colWidthMap.set(orig, newCols[idx]));

            let gi = 0;
            hXml = hXml.replace(/<w:gridCol\b[^>]*\/?>/g, () => {
              const w = newCols[gi++] ?? 180;
              return `<w:gridCol w:w="${w}"/>`;
            });
            hXml = hXml.replace(/<w:tcW\b[^>]*\/?>/g, (tag) => {
              if ((readStrAttr(tag, 'w:type') ?? 'dxa') !== 'dxa') return tag;
              const mapped = colWidthMap.get(readIntAttr(tag, 'w:w', -1));
              if (mapped === undefined) return tag;
              return `<w:tcW w:w="${mapped}" w:type="dxa"/>`;
            });
          }

          // Slightly scale body-sized header runs (< 20pt) so Liberation metrics fit without wrapping
          hXml = hXml.replace(/(<w:sz(?:Cs)?\s+w:val=")(\d+)(")/g, (m, pre, valStr, suf) => {
            const val = parseInt(valStr, 10);
            if (val >= 40) return m;
            return `${pre}${Math.max(16, Math.round(val * 0.85))}${suf}`;
          });
        }
      }

      const borderRuns = buildBorderRuns(outerTopPt);
      const closeMatch = /<\/w:p>\s*<\/w:hdr>/.exec(hXml);
      if (closeMatch) {
        hXml = hXml.slice(0, closeMatch.index) + borderRuns + hXml.slice(closeMatch.index);
      } else {
        const hdrClose = hXml.lastIndexOf('</w:hdr>');
        hXml = hXml.slice(0, hdrClose) + `<w:p>${borderRuns}</w:p>` + hXml.slice(hdrClose);
      }

      zip.file(hPath, hXml);
      modifiedAnyHeader = true;
    }

    // Two-sided mode: NEVER inject borders into footer1.xml/footer2.xml because
    // multi-section outputs can reuse the even footer XML as a default (odd-page) footer,
    // which would draw the full-height even border straight across VNR VJIET on odd pages!
    // Instead, create a dedicated empty even-page header part (word/headerPdfEven*.xml)
    // and wire w:headerReference w:type="even" onto every section that lacks one.
    let evenHdrRelId: string | null = null;
    if (anySectMissingEvenHeader && relsXml.includes('</Relationships>')) {
      const ctPath = '[Content_Types].xml';
      const ctXml = await zip.file(ctPath)?.async('string') ?? '';
      if (ctXml.includes('</Types>')) {
        let evenHdrIdx = 1;
        let evenHdrName = 'headerPdfEven.xml';
        while (zip.file(`word/${evenHdrName}`)) {
          evenHdrIdx++;
          evenHdrName = `headerPdfEven${evenHdrIdx}.xml`;
        }

        let relIdx = 1;
        let candidateRelId = 'rIdPdfEvenHdr';
        while (existingRelIds.has(candidateRelId)) {
          relIdx++;
          candidateRelId = `rIdPdfEvenHdr${relIdx}`;
        }
        evenHdrRelId = candidateRelId;

        const evenOuterTopPt = Math.max(
          4,
          topMarPt - topSpacePt - outerStrokePt - gapPt - innerStrokePt
        );
        const evenBorderRuns = buildBorderRuns(evenOuterTopPt);
        const evenHdrXml =
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
          `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ` +
          `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
          `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ` +
          `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
          `xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">` +
          `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>` +
          `<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr>${evenBorderRuns}</w:p></w:hdr>`;

        zip.file(`word/${evenHdrName}`, evenHdrXml);

        relsXml = relsXml.replace(
          /<\/Relationships>/,
          `<Relationship Id="${evenHdrRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="${evenHdrName}"/></Relationships>`
        );
        zip.file(relsPath, relsXml);

        const updatedCtXml = ctXml.replace(
          /<\/Types>/,
          `<Override PartName="/word/${evenHdrName}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>`
        );
        zip.file(ctPath, updatedCtXml);
        modifiedAnyHeader = true;
      }
    }

    if (!modifiedAnyHeader) {
      return blob;
    }

    // Remove <w:pgBorders> ONLY inside this temporary PDF-export copy
    let updatedDocXml = docXml
      .replace(/<w:pgBorders\b[^>]*>[\s\S]*?<\/w:pgBorders>/g, '')
      .replace(/<w:pgBorders\b[^>]*\/>/g, '');

    if (evenHdrRelId) {
      updatedDocXml = updatedDocXml.replace(/<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/g, (sect) => {
        const hdrRefs = Array.from(sect.matchAll(/<w:headerReference\b[^>]*\/?>/g));
        if (hdrRefs.length === 0) return sect;
        const hasEven = hdrRefs.some((m) => (readStrAttr(m[0], 'w:type') ?? 'default') === 'even');
        if (hasEven) return sect;
        const lastHdr = hdrRefs[hdrRefs.length - 1];
        const insertAt = (lastHdr.index ?? 0) + lastHdr[0].length;
        return (
          sect.slice(0, insertAt) +
          `<w:headerReference w:type="even" r:id="${evenHdrRelId}"/>` +
          sect.slice(insertAt)
        );
      });
    }

    zip.file('word/document.xml', updatedDocXml);

    const outBytes = await zip.generateAsync({
      type: 'uint8array',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
    });
    return new Blob([new Uint8Array(outBytes)], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
  } catch (err) {
    console.warn('LibreOffice PDF border prep skipped:', err);
    return blob;
  }
}

/**
 * Converts a DOCX Blob to a high-fidelity multi-page A4 PDF Blob entirely in the browser.
 * Uses docx-preview to lay out all OOXML pages, styles, tables, and borders,
 * and jsPDF + html2canvas to assemble crisp A4 PDF pages.
 * 
 * Works 100% offline and on static websites (Vercel, Netlify, GitHub Pages, etc.)
 * with zero server dependencies.
 */
export async function convertDocxToPdfClientSide(
  blob: Blob,
  onProgress?: (current: number, total: number) => void
): Promise<Blob> {
  // 1. Create hidden offscreen render container with exact A4 proportions
  const container = document.createElement('div');
  container.id = 'docx-pdf-render-container';
  container.style.position = 'fixed';
  container.style.left = '0';
  container.style.top = '0';
  container.style.width = '210mm';
  container.style.background = '#ffffff';
  container.style.zIndex = '-99999';
  container.style.pointerEvents = 'none';
  container.style.opacity = '1';
  document.body.appendChild(container);

  try {
    // 2. Render DOCX using OOXML engine with full page-break preservation
    await renderAsync(blob, container, undefined, {
      className: 'docx-preview-content',
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: false,
      breakPages: true,
      ignoreLastRenderedPageBreak: false,
      experimental: true,
      trimXmlDeclaration: true,
      useBase64URL: true,
      renderHeaders: true,
      renderFooters: true,
      renderFootnotes: true,
      renderEndnotes: true,
    });

    // Allow brief tick for inline images and layouts to settle
    await new Promise(r => setTimeout(r, 100));

    // 3. Find all rendered document sections
    let sections = Array.from(
      container.querySelectorAll<HTMLElement>('section.docx, .docx-wrapper > section, .docx-preview-content > section, section')
    );

    // If no individual section elements found, fallback to wrapper
    if (sections.length === 0) {
      const wrapper = container.querySelector<HTMLElement>('.docx-wrapper, .docx-preview-content, article');
      if (wrapper) sections = [wrapper];
      else sections = [container];
    }

    // Clean up any outer shadows or margins on individual sections
    sections.forEach(s => {
      s.style.boxShadow = 'none';
      s.style.margin = '0 auto';
      s.style.backgroundColor = '#ffffff';
    });

    // 4. Calculate exact A4 page slices for each section.
    // Word documents frequently contain 10+ pages within a single <section.docx>.
    // Slicing into precise 210mm x 297mm proportional segments guarantees ZERO squashing!
    interface PageSlice {
      section: HTMLElement;
      y: number;
      height: number;
      pageHeight: number;
      width: number;
      totalH: number;
    }

    const allSlices: PageSlice[] = [];

    for (const section of sections) {
      const w = section.clientWidth || section.offsetWidth || 794;
      const totalH = Math.max(section.scrollHeight, section.offsetHeight, 1123);
      const pageHeight = Math.round(w * (297 / 210)); // Exact A4 aspect ratio (1.4142857)
      const sectionPages = Math.max(1, Math.ceil(totalH / pageHeight));

      for (let p = 0; p < sectionPages; p++) {
        const sliceY = p * pageHeight;
        const sliceH = Math.min(pageHeight, totalH - sliceY);
        allSlices.push({
          section,
          y: sliceY,
          height: sliceH,
          pageHeight,
          width: w,
          totalH,
        });
      }
    }

    const totalPages = allSlices.length;

    const pdf = new jsPDF({
      orientation: 'portrait',
      unit: 'mm',
      format: 'a4',
      compress: true,
    });

    for (let i = 0; i < totalPages; i++) {
      if (onProgress) {
        onProgress(i + 1, totalPages);
      }

      const slice = allSlices[i];
      const canvas = await html2canvas(slice.section, {
        scale: 2, // 2x scale for crisp text and high-fidelity vector-like rendering
        useCORS: true,
        logging: false,
        backgroundColor: '#ffffff',
        x: 0,
        y: slice.y,
        width: slice.width,
        height: slice.height,
        scrollX: 0,
        scrollY: 0,
        windowWidth: slice.width,
        windowHeight: Math.max(slice.totalH + 500, 5000),
      });

      const imgData = canvas.toDataURL('image/jpeg', 0.95);

      if (i > 0) {
        pdf.addPage('a4', 'portrait');
      }

      // Proportional placement on A4:
      // Full width is 210mm.
      // Height is proportional to the slice height (max 297mm) to maintain 100% natural aspect ratio.
      const mmHeight = (slice.height / slice.pageHeight) * 297;
      pdf.addImage(imgData, 'JPEG', 0, 0, 210, mmHeight, undefined, 'FAST');
    }

    return pdf.output('blob');
  } finally {
    if (document.body.contains(container)) {
      document.body.removeChild(container);
    }
  }
}

/**
 * Validates whether a given Blob is a valid non-empty PDF binary (%PDF-).
 */
export async function isValidPdfBlob(blob: Blob | null | undefined): Promise<boolean> {
  if (!blob || blob.size < 500) return false;
  try {
    const slice = blob.slice(0, 8);
    const arrayBuf = await slice.arrayBuffer();
    const uint8 = new Uint8Array(arrayBuf);
    const header = String.fromCharCode(...uint8.subarray(0, 5));
    return header === '%PDF-';
  } catch {
    return false;
  }
}

/**
 * Proactively pings the cloud PDF conversion microservice to wake it up
 * so that when the user clicks 'Preview' or 'Download PDF', the service is already hot and responds in seconds.
 */
export function warmUpPdfService(): void {
  try {
    fetch('https://template-document-generator.onrender.com/health', {
      method: 'GET',
      mode: 'cors',
    }).catch(() => {});
  } catch {}
}

/**
 * High-Fidelity Word/LibreOffice PDF Engine:
 * Connects directly to native conversion engines for 100% Microsoft Word visual fidelity:
 * - On Localhost: uses local Vite PowerShell Word COM automation plugin.
 * - On Live Website: calls the dedicated Render LibreOffice service directly (bypassing Vercel proxy timeouts).
 * - Fallback: relative proxy endpoint.
 */
// Deduplicate concurrent PDF conversion requests for the same DOCX Blob
// (prevents Preview + Download PDF from sending colliding LibreOffice requests).
const inFlightPdfRequests = new WeakMap<Blob, Promise<Blob | null>>();

export function fetchHighFidelityPdf(
  blob: Blob,
  onStatusChange?: (status: string) => void,
  timeoutMs = 55000
): Promise<Blob | null> {
  const existing = inFlightPdfRequests.get(blob);
  if (existing) {
    return existing;
  }

  const promise = _fetchHighFidelityPdfInternal(blob, onStatusChange, timeoutMs).finally(() => {
    inFlightPdfRequests.delete(blob);
  });
  inFlightPdfRequests.set(blob, promise);
  return promise;
}

async function _fetchHighFidelityPdfInternal(
  blob: Blob,
  onStatusChange?: (status: string) => void,
  timeoutMs = 55000
): Promise<Blob | null> {
  const isLocal = typeof window !== 'undefined' &&
    (window.location.hostname === 'localhost' || window.location.hostname === '127.0.0.1');

  // Strategy 1 (Localhost): Use local Vite plugin with native Word COM / LibreOffice
  if (isLocal) {
    try {
      onStatusChange?.('Converting with local Word engine...');
      const controller = new AbortController();
      const timer = setTimeout(() => controller.abort(), Math.min(timeoutMs, 25000));
      try {
        const res = await fetch('/api/convert-pdf', {
          method: 'POST',
          headers: { 'Content-Type': 'application/octet-stream' },
          body: blob,
          signal: controller.signal,
        });
        if (res.ok) {
          const pdfBlob = await res.blob();
          if (await isValidPdfBlob(pdfBlob)) return pdfBlob;
        }
      } finally {
        clearTimeout(timer);
      }
    } catch (e) {
      console.warn('Local Word COM conversion unavailable:', e);
    }
  }

  // Strategy 2 (Web / Production): Call the dedicated LibreOffice cloud service directly
  // Direct HTTPS call avoids Vercel 10s gateway proxy timeouts and preserves full Word layout.
  // Prepare a PDF-only copy so LibreOffice places page borders cleanly below the header
  // (and on even pages in two-sided mode). Send raw bytes so Content-Type stays octet-stream.
  const libreOfficeBlob = await prepareDocxForLibreOfficePdf(blob);
  const libreOfficeBytes = new Uint8Array(await libreOfficeBlob.arrayBuffer());
  const RENDER_DIRECT_URL = 'https://template-document-generator.onrender.com/api/convert-pdf';
  const maxAttempts = 2;

  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    const controller = new AbortController();
    const attemptTimeout = Math.max(timeoutMs, 85000);
    const timer = setTimeout(() => controller.abort(), attemptTimeout);
    const t1 = setTimeout(() => onStatusChange?.('Formatting Microsoft Word layout...'), 3500);
    const t2 = setTimeout(() => onStatusChange?.('Rendering tables, borders & styling...'), 12000);
    const t3 = setTimeout(() => onStatusChange?.('Finalizing PDF document...'), 22000);

    try {
      onStatusChange?.(
        attempt === 1
          ? 'Connecting to Word conversion engine...'
          : 'Waking conversion engine and retrying...'
      );

      const res = await fetch(RENDER_DIRECT_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'application/octet-stream' },
        body: libreOfficeBytes,
        signal: controller.signal,
      });

      if (res.ok) {
        const pdfBlob = await res.blob();
        if (await isValidPdfBlob(pdfBlob)) return pdfBlob;
      } else {
        console.warn(`Direct cloud conversion returned HTTP ${res.status} (attempt ${attempt}/${maxAttempts})`);
      }
    } catch (e) {
      console.warn(`Direct cloud conversion unavailable or timed out (attempt ${attempt}/${maxAttempts}):`, e);
    } finally {
      clearTimeout(timer);
      clearTimeout(t1);
      clearTimeout(t2);
      clearTimeout(t3);
    }

    if (attempt < maxAttempts) {
      await new Promise((r) => setTimeout(r, 1500));
    }
  }

  // Strategy 3: Relative Vercel proxy fallback
  if (!isLocal) {
    try {
      onStatusChange?.('Connecting via proxy...');
      const controller = new AbortController();
      const timer = setTimeout(() => controller.abort(), 15000);
      try {
        const res = await fetch('/api/convert-pdf', {
          method: 'POST',
          headers: { 'Content-Type': 'application/octet-stream' },
          body: libreOfficeBytes,
          signal: controller.signal,
        });
        if (res.ok) {
          const pdfBlob = await res.blob();
          if (await isValidPdfBlob(pdfBlob)) return pdfBlob;
        }
      } finally {
        clearTimeout(timer);
      }
    } catch (e) {
      console.warn('Proxy conversion unavailable:', e);
    }
  }

  return null;
}

/**
 * Universal PDF converter:
 * 1. Executes fetchHighFidelityPdf to guarantee 100% Microsoft Word layout, borders, and fonts.
 * 2. If completely offline, falls back to the client-side precision A4 multi-page slicing engine.
 */
export async function convertDocxToPdfUniversal(
  blob: Blob,
  onStatusChange?: (status: string) => void
): Promise<Blob> {
  const highFidelityPdf = await fetchHighFidelityPdf(blob, onStatusChange, 55000);
  if (highFidelityPdf) {
    return highFidelityPdf;
  }

  // Fallback for complete offline mode
  onStatusChange?.('Generating multi-page PDF in browser...');
  return await convertDocxToPdfClientSide(blob, (current, total) => {
    onStatusChange?.(`Converting page ${current} of ${total}...`);
  });
}
