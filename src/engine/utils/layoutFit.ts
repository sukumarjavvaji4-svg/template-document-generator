// ─── Template-Aware Layout Fitting (Images & Tables) ─────────────────────────
//
// Adjusts oversized images and tables from uploaded .docx documents so they fit
// cleanly inside the target template's printable area (between page margins and
// page borders), even when the uploaded document has zero or narrow margins.
//
// Pure raw-XML string transformations (depth-aware, NO cross-document DOM
// re-serialization) so OOXML namespace prefixes and xml:space="preserve" stay
// completely intact.

export const EMU_PER_TWIP = 635; // 914,400 EMU/in ÷ 1,440 twips/in
export const EMU_PER_PT = 12700; // 914,400 EMU/in ÷ 72 pt/in

export interface ContentBox {
  pageWidthTwips: number;
  pageHeightTwips: number;
  leftMarginTwips: number;
  rightMarginTwips: number;
  topMarginTwips: number;
  bottomMarginTwips: number;
  headerTwips: number;
  footerTwips: number;
  gutterTwips: number;
  /** Exact horizontal printable width inside margins/borders (twips). */
  maxWidthTwips: number;
  /** Safe vertical printable height inside margins/headers/footers (twips). */
  maxHeightTwips: number;
  /** Same as maxWidthTwips converted to EMUs. */
  maxWidthEmu: number;
  /** Same as maxHeightTwips converted to EMUs. */
  maxHeightEmu: number;
}

export interface LayoutFitOptions {
  fitImages: boolean;
  fitTables: boolean;
  /** Optional explicit width/height ceiling in EMUs (0 or undefined = use template box). */
  maxImageWidthEmu?: number;
  maxImageHeightEmu?: number;
  /** Optional minimum proportional scale for images (e.g. 0.1 = never shrink below 10%). */
  minImageScale?: number;
}

interface TagBlock {
  start: number;
  end: number; // exclusive
  openTagEnd: number; // index right after '>'
  closeTagStart: number; // index of '</...' (or end if self-closing)
  selfClosing: boolean;
  xml: string;
}

// ─── ECMA-376 Schema Ordering ────────────────────────────────────────────────

const TBL_PR_ORDER = [
  'w:tblStyle',
  'w:tblpPr',
  'w:tblOverlap',
  'w:bidiVisual',
  'w:tblStyleRowBandSize',
  'w:tblStyleColBandSize',
  'w:tblW',
  'w:jc',
  'w:tblCellSpacing',
  'w:tblInd',
  'w:tblBorders',
  'w:shd',
  'w:tblLayout',
  'w:tblCellMar',
  'w:tblLook',
  'w:tblCaption',
  'w:tblDescription',
];

const TC_PR_ORDER = [
  'w:cnfStyle',
  'w:tcW',
  'w:gridSpan',
  'w:hMerge',
  'w:vMerge',
  'w:tcBorders',
  'w:shd',
  'w:noWrap',
  'w:tcMar',
  'w:textDirection',
  'w:tcFitText',
  'w:vAlign',
  'w:hideMark',
  'w:headers',
];

// ─── Template Printable Box Calculation ──────────────────────────────────────

function readIntAttr(tag: string, attrName: string, fallback: number): number {
  const re = new RegExp(`\\b${attrName}="(-?\\d+)"`);
  const m = re.exec(tag);
  return m ? parseInt(m[1], 10) : fallback;
}

function readStrAttr(tag: string, attrName: string): string | null {
  const re = new RegExp(`\\b${attrName}="([^"]*)"`);
  const m = re.exec(tag);
  return m ? m[1] : null;
}

function parseBorderInsetTwips(borderBlock: string, side: 'left' | 'right' | 'top' | 'bottom'): number {
  const sideMatch = new RegExp(`<w:${side}\\b[^>]*\\/>`).exec(borderBlock);
  if (!sideMatch) return 0;
  const tag = sideMatch[0];
  const val = readStrAttr(tag, 'w:val');
  if (!val || val === 'none' || val === 'nil') return 0;
  const spacePt = readIntAttr(tag, 'w:space', 0);
  const szEighthsPt = readIntAttr(tag, 'w:sz', 0);
  // 1 pt = 20 twips, 1/8 pt = 2.5 twips. Add extra factor for multi-line borders (double/triple/thinThick).
  const isCompound = /double|triple|thinThick|thickThin/i.test(val);
  const borderThickness = Math.ceil(szEighthsPt * 2.5 * (isCompound ? 1.8 : 1));
  return spacePt * 20 + borderThickness;
}

/**
 * Derive exact printable width & height from a template's <w:sectPr> XML.
 * Falls back to A4 with 1-inch margins if attributes are missing.
 */
export function computeContentBox(sectPrXml: string): ContentBox {
  const pgSzTag = /<w:pgSz\b[^>]*\/?>/.exec(sectPrXml)?.[0] ?? '';
  const pgMarTag = /<w:pgMar\b[^>]*\/?>/.exec(sectPrXml)?.[0] ?? '';

  const pageWidthTwips = readIntAttr(pgSzTag, 'w:w', 11906);
  const pageHeightTwips = readIntAttr(pgSzTag, 'w:h', 16838);

  const leftMarginTwips = Math.max(0, readIntAttr(pgMarTag, 'w:left', 1440));
  const rightMarginTwips = Math.max(0, readIntAttr(pgMarTag, 'w:right', 1440));
  const topMarginTwips = Math.max(0, readIntAttr(pgMarTag, 'w:top', 1440));
  const bottomMarginTwips = Math.max(0, readIntAttr(pgMarTag, 'w:bottom', 1440));
  const headerTwips = Math.max(0, readIntAttr(pgMarTag, 'w:header', 720));
  const footerTwips = Math.max(0, readIntAttr(pgMarTag, 'w:footer', 720));
  const gutterTwips = Math.max(0, readIntAttr(pgMarTag, 'w:gutter', 0));

  let effectiveLeft = leftMarginTwips + gutterTwips;
  let effectiveRight = rightMarginTwips;
  let effectiveTop = Math.max(topMarginTwips, headerTwips > 0 ? headerTwips + 360 : topMarginTwips);
  let effectiveBottom = Math.max(bottomMarginTwips, footerTwips > 0 ? footerTwips + 144 : bottomMarginTwips);

  // If page borders are offset from the PAGE edge, ensure content stays inside the borders.
  // When offsetFrom is omitted or "text" (Word's default, incl. VNR VJIET templates), the border
  // already sits OUTSIDE the text margins by w:space pt, so the margin width is safely inside.
  const pgBordersMatch = /<w:pgBorders\b([^>]*)>([\s\S]*?)<\/w:pgBorders>/.exec(sectPrXml);
  if (pgBordersMatch) {
    const borderAttrs = pgBordersMatch[1];
    const borderInner = pgBordersMatch[2];
    const offsetFrom = readStrAttr(borderAttrs, 'w:offsetFrom') ?? 'text';
    if (offsetFrom === 'page') {
      const paddingTwips = 140; // 7 pt inner breathing room
      effectiveLeft = Math.max(effectiveLeft, parseBorderInsetTwips(borderInner, 'left') + paddingTwips);
      effectiveRight = Math.max(effectiveRight, parseBorderInsetTwips(borderInner, 'right') + paddingTwips);
      effectiveTop = Math.max(effectiveTop, parseBorderInsetTwips(borderInner, 'top') + paddingTwips);
      effectiveBottom = Math.max(effectiveBottom, parseBorderInsetTwips(borderInner, 'bottom') + paddingTwips);
    }
  }

  const maxWidthTwips = Math.max(1440, pageWidthTwips - effectiveLeft - effectiveRight);
  const maxHeightTwips = Math.max(2880, pageHeightTwips - effectiveTop - effectiveBottom);

  return {
    pageWidthTwips,
    pageHeightTwips,
    leftMarginTwips,
    rightMarginTwips,
    topMarginTwips,
    bottomMarginTwips,
    headerTwips,
    footerTwips,
    gutterTwips,
    maxWidthTwips,
    maxHeightTwips,
    maxWidthEmu: maxWidthTwips * EMU_PER_TWIP,
    maxHeightEmu: maxHeightTwips * EMU_PER_TWIP,
  };
}

// ─── Depth-Aware XML Block Scanner ───────────────────────────────────────────

function isTagChar(ch: string | undefined): boolean {
  return ch !== undefined && /[a-zA-Z0-9_:-]/.test(ch);
}

/**
 * Find the next opening tag matching `tagName` at or after `fromIndex`.
 * Respects tag boundaries so searching `w:tbl` never matches `w:tblPr`.
 */
function findOpenTag(xml: string, tagName: string, fromIndex: number): number {
  const needle = `<${tagName}`;
  let idx = fromIndex;
  while (idx < xml.length) {
    const pos = xml.indexOf(needle, idx);
    if (pos < 0) return -1;
    const after = xml[pos + needle.length];
    if (after === '>' || after === '/' || after === ' ' || after === '\t' || after === '\n' || after === '\r') {
      return pos;
    }
    idx = pos + needle.length;
  }
  return -1;
}

/**
 * Find the end index (after `>`) of an opening tag starting at `start`,
 * respecting quoted attribute values.
 */
function findTagEnd(xml: string, start: number): { end: number; selfClosing: boolean } {
  let inQuote: string | null = null;
  for (let i = start; i < xml.length; i++) {
    const ch = xml[i];
    if (inQuote) {
      if (ch === inQuote) inQuote = null;
    } else if (ch === '"' || ch === "'") {
      inQuote = ch;
    } else if (ch === '>') {
      const prev = xml[i - 1];
      return { end: i + 1, selfClosing: prev === '/' };
    }
  }
  return { end: xml.length, selfClosing: false };
}

/**
 * Return all top-level (depth 0 relative to `xml`) occurrences of `<tagName ...>...</tagName>`
 * or `<tagName .../>` within `xml`.
 */
function findDirectBlocks(xml: string, tagName: string): TagBlock[] {
  const blocks: TagBlock[] = [];
  const openNeedle = `<${tagName}`;
  const closeNeedle = `</${tagName}`;
  let pos = 0;

  while (pos < xml.length) {
    const start = findOpenTag(xml, tagName, pos);
    if (start < 0) break;

    const { end: openTagEnd, selfClosing } = findTagEnd(xml, start);
    if (selfClosing) {
      blocks.push({
        start,
        end: openTagEnd,
        openTagEnd,
        closeTagStart: openTagEnd,
        selfClosing: true,
        xml: xml.slice(start, openTagEnd),
      });
      pos = openTagEnd;
      continue;
    }

    let depth = 1;
    let scan = openTagEnd;
    let closeStart = -1;
    let closeEnd = -1;

    while (depth > 0 && scan < xml.length) {
      const nextOpen = findOpenTag(xml, tagName, scan);
      const nextClose = xml.indexOf(closeNeedle, scan);

      if (nextClose < 0) break;

      if (nextOpen >= 0 && nextOpen < nextClose) {
        const inner = findTagEnd(xml, nextOpen);
        if (!inner.selfClosing) depth++;
        scan = inner.end;
      } else {
        // Verify closing tag boundary (`</w:tbl>` or `</w:tbl >`)
        const afterClose = xml[nextClose + closeNeedle.length];
        if (!isTagChar(afterClose)) {
          const closeTagEnd = xml.indexOf('>', nextClose);
          if (closeTagEnd < 0) break;
          depth--;
          if (depth === 0) {
            closeStart = nextClose;
            closeEnd = closeTagEnd + 1;
          }
          scan = closeTagEnd + 1;
        } else {
          scan = nextClose + closeNeedle.length;
        }
      }
    }

    if (closeStart >= 0 && closeEnd > closeStart) {
      blocks.push({
        start,
        end: closeEnd,
        openTagEnd,
        closeTagStart: closeStart,
        selfClosing: false,
        xml: xml.slice(start, closeEnd),
      });
      pos = closeEnd;
    } else {
      // Unclosed malformed tag — stop scanning safely
      break;
    }
  }

  return blocks;
}

/**
 * Find the single direct child block `childTag` inside an element's inner XML.
 * Ignores occurrences nested inside deeper `<w:tbl>` or `<w:p>` elements.
 */
function findDirectChildPropBlock(innerXml: string, propTag: string): TagBlock | null {
  // Properties elements (tblPr, tblGrid, tcPr, trPr, pPr) always appear at the very
  // beginning of their parent before any nested tables/paragraphs/runs.
  const firstTbl = findOpenTag(innerXml, 'w:tbl', 0);
  const firstTr = findOpenTag(innerXml, 'w:tr', 0);
  const firstTc = findOpenTag(innerXml, 'w:tc', 0);
  const firstP = findOpenTag(innerXml, 'w:p', 0);
  const candidates = [firstTbl, firstTr, firstTc, firstP].filter(i => i >= 0);
  const limit = candidates.length > 0 ? Math.min(...candidates) : innerXml.length;

  const start = findOpenTag(innerXml, propTag, 0);
  if (start < 0 || start >= limit) return null;

  const { end: openTagEnd, selfClosing } = findTagEnd(innerXml, start);
  if (selfClosing) {
    return {
      start,
      end: openTagEnd,
      openTagEnd,
      closeTagStart: openTagEnd,
      selfClosing: true,
      xml: innerXml.slice(start, openTagEnd),
    };
  }
  const closeStr = `</${propTag}>`;
  const closeStart = innerXml.indexOf(closeStr, openTagEnd);
  if (closeStart < 0) return null;
  const end = closeStart + closeStr.length;
  return {
    start,
    end,
    openTagEnd,
    closeTagStart: closeStart,
    selfClosing: false,
    xml: innerXml.slice(start, end),
  };
}

/**
 * Replace or insert a child element inside `<w:tblPr>` or `<w:tcPr>` following ECMA-376 order.
 */
function upsertPropChild(
  propXml: string,
  containerTag: string,
  childTag: string,
  newChildXml: string,
  schemaOrder: string[]
): string {
  // Normalize self-closing container e.g. <w:tblPr/>
  const openTagInfo = findTagEnd(propXml, 0);
  let openTag = propXml.slice(0, openTagInfo.end);
  let inner = '';
  const closeTag = `</${containerTag}>`;

  if (openTagInfo.selfClosing) {
    openTag = openTag.replace(/\s*\/>$/, '>');
    inner = '';
  } else {
    const closeIdx = propXml.lastIndexOf(closeTag);
    if (closeIdx < 0) return propXml;
    inner = propXml.slice(openTagInfo.end, closeIdx);
  }

  // Replace if child already exists
  const existingPos = findOpenTag(inner, childTag, 0);
  if (existingPos >= 0) {
    const existingEndInfo = findTagEnd(inner, existingPos);
    if (existingEndInfo.selfClosing) {
      return `${openTag}${inner.slice(0, existingPos)}${newChildXml}${inner.slice(existingEndInfo.end)}${closeTag}`;
    }
    const childClose = `</${childTag}>`;
    const childCloseIdx = inner.indexOf(childClose, existingEndInfo.end);
    if (childCloseIdx >= 0) {
      return `${openTag}${inner.slice(0, existingPos)}${newChildXml}${inner.slice(childCloseIdx + childClose.length)}${closeTag}`;
    }
  }

  // Otherwise insert before the first sibling that comes later in the OOXML schema
  const targetRank = schemaOrder.indexOf(childTag);
  let insertAt = inner.length;
  if (targetRank >= 0) {
    for (let r = targetRank + 1; r < schemaOrder.length; r++) {
      const siblingPos = findOpenTag(inner, schemaOrder[r], 0);
      if (siblingPos >= 0 && siblingPos < insertAt) {
        insertAt = siblingPos;
      }
    }
  }

  return `${openTag}${inner.slice(0, insertAt)}${newChildXml}${inner.slice(insertAt)}${closeTag}`;
}

function removePropChild(xml: string, childTag: string): string {
  const blocks = findDirectBlocks(xml, childTag);
  if (blocks.length === 0) return xml;
  let out = '';
  let cursor = 0;
  for (const b of blocks) {
    out += xml.slice(cursor, b.start);
    cursor = b.end;
  }
  out += xml.slice(cursor);
  return out;
}

// ─── Image Width/Height Fitting ──────────────────────────────────────────────

function cssLengthToEmu(rawValue: string): number | null {
  const m = /^\s*([\d.]+)\s*(pt|in|cm|mm|px)?\s*$/i.exec(rawValue);
  if (!m) return null;
  const num = parseFloat(m[1]);
  if (!Number.isFinite(num) || num <= 0) return null;
  const unit = (m[2] ?? 'pt').toLowerCase();
  switch (unit) {
    case 'pt': return num * EMU_PER_PT;
    case 'in': return num * 914400;
    case 'cm': return num * 360000;
    case 'mm': return num * 36000;
    case 'px': return num * 9525;
    default: return num * EMU_PER_PT;
  }
}

function emuToPtStr(emu: number): string {
  return `${(emu / EMU_PER_PT).toFixed(2)}pt`;
}

function setExtentAttrs(tag: string, newCx: number, newCy: number): string {
  let updated = tag.replace(/\bcx="\d+"/, `cx="${newCx}"`);
  updated = updated.replace(/\bcy="\d+"/, `cy="${newCy}"`);
  return updated;
}

function clampAnchorHorizontalPosition(
  drawingXml: string,
  newCx: number,
  contentBox: ContentBox,
  availWidthEmu: number
): string {
  if (!drawingXml.includes('<wp:anchor')) return drawingXml;

  const pageWidthEmu = contentBox.pageWidthTwips * EMU_PER_TWIP;
  const leftMarginEmu = (contentBox.leftMarginTwips + contentBox.gutterTwips) * EMU_PER_TWIP;
  const rightMarginEmu = contentBox.rightMarginTwips * EMU_PER_TWIP;

  return drawingXml.replace(
    /<wp:positionH\b([^>]*)>([\s\S]*?)<\/wp:positionH>/,
    (full, attrs: string, inner: string) => {
      const relFrom = readStrAttr(attrs, 'relativeFrom') ?? 'column';
      const offsetMatch = /<wp:posOffset>(-?\d+)<\/wp:posOffset>/.exec(inner);
      if (!offsetMatch) return full;

      const offset = parseInt(offsetMatch[1], 10);

      if (relFrom === 'page') {
        const rightEdge = offset + newCx;
        const allowedRight = pageWidthEmu - rightMarginEmu;
        if (offset < leftMarginEmu || rightEdge > allowedRight) {
          const maxOffset = Math.max(0, availWidthEmu - newCx);
          const clamped = Math.min(maxOffset, Math.max(0, offset - leftMarginEmu));
          const newAttrs = attrs.replace(/relativeFrom="page"/, 'relativeFrom="margin"');
          const newInner = inner.replace(/<wp:posOffset>-?\d+<\/wp:posOffset>/, `<wp:posOffset>${clamped}</wp:posOffset>`);
          return `<wp:positionH${newAttrs}>${newInner}</wp:positionH>`;
        }
      } else if (relFrom === 'column' || relFrom === 'margin') {
        const maxOffset = Math.max(0, availWidthEmu - newCx);
        if (offset < 0 || offset > maxOffset) {
          const clamped = Math.min(maxOffset, Math.max(0, offset));
          const newInner = inner.replace(/<wp:posOffset>-?\d+<\/wp:posOffset>/, `<wp:posOffset>${clamped}</wp:posOffset>`);
          return `<wp:positionH${attrs}>${newInner}</wp:positionH>`;
        }
      }

      return full;
    }
  );
}

function fitDrawingElement(
  drawingXml: string,
  availWidthEmu: number,
  maxHeightEmu: number,
  minScale: number,
  contentBox: ContentBox
): { xml: string; finalHeightEmu: number } {
  const extentMatch = /<wp:extent\b[^>]*\/?>/.exec(drawingXml);
  if (!extentMatch) return { xml: drawingXml, finalHeightEmu: 0 };

  const extentTag = extentMatch[0];
  const origCx = readIntAttr(extentTag, 'cx', 0);
  const origCy = readIntAttr(extentTag, 'cy', 0);
  if (origCx <= 0 || origCy <= 0) return { xml: drawingXml, finalHeightEmu: Math.max(0, origCy) };

  const scaleW = origCx > availWidthEmu ? availWidthEmu / origCx : 1;
  const scaleH = origCy > maxHeightEmu ? maxHeightEmu / origCy : 1;
  let scale = Math.min(scaleW, scaleH);

  if (scale >= 1) {
    const anchored = clampAnchorHorizontalPosition(drawingXml, origCx, contentBox, availWidthEmu);
    return { xml: anchored, finalHeightEmu: origCy };
  }

  if (scale < minScale) {
    scale = minScale;
  }

  const newCx = Math.max(1, Math.round(origCx * scale));
  const newCy = Math.max(1, Math.round(origCy * scale));

  // Scale <wp:extent .../>
  let updated = drawingXml.replace(/<wp:extent\b[^>]*\/?>/, (tag) => setExtentAttrs(tag, newCx, newCy));

  // Scale all DrawingML <a:ext cx="..." cy="..."/> (skipping extension-list <a:ext uri="..."/>)
  // Using the same proportional scale preserves grouped shape / SmartArt proportions.
  updated = updated.replace(/<a:ext\b[^>]*\/?>/g, (tag) => {
    const cx = readIntAttr(tag, 'cx', -1);
    const cy = readIntAttr(tag, 'cy', -1);
    if (cx <= 0 || cy <= 0) return tag;
    if (cx === origCx && cy === origCy) {
      return setExtentAttrs(tag, newCx, newCy);
    }
    return setExtentAttrs(tag, Math.max(1, Math.round(cx * scale)), Math.max(1, Math.round(cy * scale)));
  });

  updated = clampAnchorHorizontalPosition(updated, newCx, contentBox, availWidthEmu);
  return { xml: updated, finalHeightEmu: newCy };
}

function fitVmlPictElement(
  pictXml: string,
  availWidthEmu: number,
  maxHeightEmu: number,
  minScale: number
): string {
  return pictXml.replace(/style="([^"]*)"/g, (full, styleStr: string) => {
    const wMatch = /(^|;)\s*width\s*:\s*([^;]+)/i.exec(styleStr);
    const hMatch = /(^|;)\s*height\s*:\s*([^;]+)/i.exec(styleStr);
    if (!wMatch || !hMatch) return full;

    const origW = cssLengthToEmu(wMatch[2]);
    const origH = cssLengthToEmu(hMatch[2]);
    if (!origW || !origH) return full;

    const scaleW = origW > availWidthEmu ? availWidthEmu / origW : 1;
    const scaleH = origH > maxHeightEmu ? maxHeightEmu / origH : 1;
    let scale = Math.min(scaleW, scaleH);
    if (scale >= 1) return full;
    if (scale < minScale) scale = minScale;

    const newW = origW * scale;
    const newH = origH * scale;
    let updated = styleStr.replace(/(^|;)(\s*width\s*:\s*)[^;]+/i, `$1$2${emuToPtStr(newW)}`);
    updated = updated.replace(/(^|;)(\s*height\s*:\s*)[^;]+/i, `$1$2${emuToPtStr(newH)}`);
    return `style="${updated}"`;
  });
}

function fitParagraphImages(
  paraXml: string,
  maxWidthTwips: number,
  maxHeightTwips: number,
  contentBox: ContentBox,
  options: LayoutFitOptions
): string {
  if (!paraXml.includes('<w:drawing') && !paraXml.includes('<w:pict')) {
    return paraXml;
  }

  const openEndInfo = findTagEnd(paraXml, 0);
  const closeIdx = paraXml.lastIndexOf('</w:p>');
  if (openEndInfo.selfClosing || closeIdx < 0) return paraXml;

  const openTag = paraXml.slice(0, openEndInfo.end);
  let inner = paraXml.slice(openEndInfo.end, closeIdx);
  const closeTag = paraXml.slice(closeIdx);

  // Respect paragraph indentation while clamping negative indents so images stay inside borders
  let availWidthTwips = maxWidthTwips;
  const pPrBlock = findDirectChildPropBlock(inner, 'w:pPr');
  let pPrXml = pPrBlock?.xml ?? '';
  let maxInlineHeightEmu = 0;

  if (pPrXml) {
    const indMatch = /<w:ind\b[^>]*\/?>/.exec(pPrXml);
    if (indMatch) {
      let indTag = indMatch[0];
      let leftInd = readIntAttr(indTag, 'w:left', readIntAttr(indTag, 'w:start', 0));
      let rightInd = readIntAttr(indTag, 'w:right', readIntAttr(indTag, 'w:end', 0));
      let changedInd = false;

      if (leftInd < 0) {
        indTag = indTag.replace(/\bw:(?:left|start)="-\d+"/, (m) => m.replace(/-\d+/, '0'));
        leftInd = 0;
        changedInd = true;
      }
      if (rightInd < 0) {
        indTag = indTag.replace(/\bw:(?:right|end)="-\d+"/, (m) => m.replace(/-\d+/, '0'));
        rightInd = 0;
        changedInd = true;
      }
      if (changedInd) {
        pPrXml = pPrXml.slice(0, indMatch.index) + indTag + pPrXml.slice(indMatch.index + indMatch[0].length);
      }

      const positiveIndent = Math.max(0, leftInd) + Math.max(0, rightInd);
      if (positiveIndent > 0 && positiveIndent < maxWidthTwips * 0.7) {
        availWidthTwips = maxWidthTwips - positiveIndent;
      }
    }
  }

  const maxW = options.maxImageWidthEmu && options.maxImageWidthEmu > 0
    ? Math.min(availWidthTwips * EMU_PER_TWIP, options.maxImageWidthEmu)
    : availWidthTwips * EMU_PER_TWIP;
  const maxH = options.maxImageHeightEmu && options.maxImageHeightEmu > 0
    ? Math.min(maxHeightTwips * EMU_PER_TWIP, options.maxImageHeightEmu)
    : maxHeightTwips * EMU_PER_TWIP;
  const minScale = options.minImageScale ?? 0.1;

  // Replace <w:drawing> blocks (Word <w:drawing> elements never nest inside each other)
  if (inner.includes('<w:drawing')) {
    inner = inner.replace(/<w:drawing\b[\s\S]*?<\/w:drawing>/g, (drw) => {
      const { xml, finalHeightEmu } = fitDrawingElement(drw, maxW, maxH, minScale, contentBox);
      if (drw.includes('<wp:inline') && finalHeightEmu > maxInlineHeightEmu) {
        maxInlineHeightEmu = finalHeightEmu;
      }
      return xml;
    });
  }

  // Replace <w:pict> blocks (legacy VML images)
  if (inner.includes('<w:pict')) {
    inner = inner.replace(/<w:pict\b[\s\S]*?<\/w:pict>/g, (pict) =>
      fitVmlPictElement(pict, maxW, maxH, minScale)
    );
  }

  // Guard against w:lineRule="exact" clipping an inline image vertically
  if (maxInlineHeightEmu > 0 && pPrXml && pPrXml.includes('w:lineRule="exact"')) {
    const spacingMatch = /<w:spacing\b[^>]*\/?>/.exec(pPrXml);
    if (spacingMatch) {
      const lineVal = readIntAttr(spacingMatch[0], 'w:line', 0);
      const imageHeightTwips = maxInlineHeightEmu / EMU_PER_TWIP;
      if (lineVal > 0 && lineVal < imageHeightTwips) {
        const fixedSpacing = spacingMatch[0].replace(/w:lineRule="exact"/, 'w:lineRule="auto"');
        pPrXml = pPrXml.slice(0, spacingMatch.index) + fixedSpacing + pPrXml.slice(spacingMatch.index + spacingMatch[0].length);
      }
    }
  }

  // Apply updated <w:pPr> back
  if (pPrBlock && pPrXml !== pPrBlock.xml) {
    inner = inner.slice(0, pPrBlock.start) + pPrXml + inner.slice(pPrBlock.end);
  }

  return openTag + inner + closeTag;
}

// ─── Table Width Fitting ─────────────────────────────────────────────────────

interface ParsedMar {
  left: number;
  right: number;
  hasLeft: boolean;
  hasRight: boolean;
}

function readCellHorizMargins(marXml: string | null): ParsedMar {
  if (!marXml) return { left: 0, right: 0, hasLeft: false, hasRight: false };
  const leftTag = /<w:(?:left|start)\b[^>]*\/?>/.exec(marXml)?.[0];
  const rightTag = /<w:(?:right|end)\b[^>]*\/?>/.exec(marXml)?.[0];
  return {
    left: leftTag ? Math.max(0, readIntAttr(leftTag, 'w:w', 0)) : 0,
    right: rightTag ? Math.max(0, readIntAttr(rightTag, 'w:w', 0)) : 0,
    hasLeft: Boolean(leftTag),
    hasRight: Boolean(rightTag),
  };
}

function scaleHorizMargins(marXml: string, scale: number, maxTotalPad: number): string {
  const m = readCellHorizMargins(marXml);
  const total = m.left + m.right;
  if (total <= 0) return marXml;

  let targetLeft = Math.round(m.left * scale);
  let targetRight = Math.round(m.right * scale);
  // Ensure margins stay sane while leaving room for cell text
  if (m.left > 0) targetLeft = Math.max(Math.min(m.left, 40), targetLeft);
  if (m.right > 0) targetRight = Math.max(Math.min(m.right, 40), targetRight);

  if (targetLeft + targetRight > maxTotalPad && maxTotalPad > 0) {
    const capScale = maxTotalPad / (targetLeft + targetRight);
    targetLeft = Math.floor(targetLeft * capScale);
    targetRight = Math.floor(targetRight * capScale);
  }

  let out = marXml;
  if (m.hasLeft) {
    out = out.replace(/(<w:(?:left|start)\b[^>]*\bw:w=")\d+(")/, `$1${targetLeft}$2`);
  }
  if (m.hasRight) {
    out = out.replace(/(<w:(?:right|end)\b[^>]*\bw:w=")\d+(")/, `$1${targetRight}$2`);
  }
  return out;
}

function scaleWidthsProportionally(widths: number[], targetTotal: number): number[] {
  const n = widths.length;
  if (n === 0) return [];
  const sum = widths.reduce((a, b) => a + b, 0);
  if (sum <= 0) {
    const base = Math.floor(targetTotal / n);
    return widths.map((_, i) => (i === n - 1 ? targetTotal - base * (n - 1) : base));
  }

  const minCol = Math.min(180, Math.max(1, Math.floor(targetTotal / n)));
  const scaled = widths.map(w => Math.max(minCol, Math.round((w / sum) * targetTotal)));

  // Absorb rounding drift / min-col clamping across the widest columns so sum === targetTotal exactly
  let diff = targetTotal - scaled.reduce((a, b) => a + b, 0);
  if (diff !== 0) {
    const indices = scaled.map((v, i) => ({ v, i })).sort((a, b) => b.v - a.v);
    for (let k = 0; k < indices.length && diff !== 0; k++) {
      const idx = indices[k].i;
      if (diff > 0) {
        scaled[idx] += diff;
        diff = 0;
      } else {
        const reducible = scaled[idx] - minCol;
        if (reducible > 0) {
          const take = Math.min(reducible, -diff);
          scaled[idx] -= take;
          diff += take;
        }
      }
    }
    if (diff !== 0) {
      scaled[n - 1] = Math.max(1, scaled[n - 1] + diff);
    }
  }

  return scaled;
}

function fitCellChildren(
  cellInnerXml: string,
  cellInnerWidthTwips: number,
  maxHeightTwips: number,
  contentBox: ContentBox,
  options: LayoutFitOptions
): string {
  const safeInnerW = Math.max(180, cellInnerWidthTwips);
  const childTags = [...findDirectBlocks(cellInnerXml, 'w:p').map(b => ({ b, kind: 'p' as const })),
                     ...findDirectBlocks(cellInnerXml, 'w:tbl').map(b => ({ b, kind: 'tbl' as const }))]
    .sort((a, c) => a.b.start - c.b.start);

  if (childTags.length === 0) return cellInnerXml;

  let out = '';
  let cursor = 0;
  for (const { b, kind } of childTags) {
    if (b.start < cursor) continue;
    out += cellInnerXml.slice(cursor, b.start);
    if (kind === 'tbl') {
      out += fitTableElement(b.xml, safeInnerW, maxHeightTwips, contentBox, options);
    } else if (options.fitImages) {
      out += fitParagraphImages(b.xml, safeInnerW, maxHeightTwips, contentBox, options);
    } else {
      out += b.xml;
    }
    cursor = b.end;
  }
  out += cellInnerXml.slice(cursor);
  return out;
}

function fitTableElement(
  tableXml: string,
  maxWidthTwips: number,
  maxHeightTwips: number,
  contentBox: ContentBox,
  options: LayoutFitOptions
): string {
  const openEndInfo = findTagEnd(tableXml, 0);
  const closeIdx = tableXml.lastIndexOf('</w:tbl>');
  if (openEndInfo.selfClosing || closeIdx < 0) return tableXml;

  const openTag = tableXml.slice(0, openEndInfo.end);
  const inner = tableXml.slice(openEndInfo.end, closeIdx);
  const closeTag = tableXml.slice(closeIdx);

  const tblPrBlock = findDirectChildPropBlock(inner, 'w:tblPr');
  const tblGridBlock = findDirectChildPropBlock(inner, 'w:tblGrid');
  const rows = findDirectBlocks(inner, 'w:tr');

  let tblPrXml = tblPrBlock?.xml ?? '<w:tblPr></w:tblPr>';
  let tblGridXml = tblGridBlock?.xml ?? '';

  // Read table properties
  const tblWTag = /<w:tblW\b[^>]*\/?>/.exec(tblPrXml)?.[0] ?? '';
  const tblWType = tblWTag ? (readStrAttr(tblWTag, 'w:type') ?? 'dxa') : '';
  const tblWVal = tblWTag ? readIntAttr(tblWTag, 'w:w', 0) : 0;

  const tblIndTag = /<w:tblInd\b[^>]*\/?>/.exec(tblPrXml)?.[0] ?? '';
  const tblIndType = tblIndTag ? (readStrAttr(tblIndTag, 'w:type') ?? 'dxa') : '';
  const rawTblInd = tblIndTag && tblIndType === 'dxa' ? readIntAttr(tblIndTag, 'w:w', 0) : 0;

  // Detect floating table (<w:tblpPr>) that would extend past left/right borders
  let removeTblpPr = false;
  const tblpPrTag = /<w:tblpPr\b[^>]*\/?>/.exec(tblPrXml)?.[0] ?? '';
  if (tblpPrTag) {
    const tblpX = readIntAttr(tblpPrTag, 'w:tblpX', 0);
    const horzAnchor = readStrAttr(tblpPrTag, 'w:horzAnchor') ?? 'text';
    if (
      tblpX < 0 ||
      (horzAnchor === 'page' && tblpX < (contentBox.leftMarginTwips + contentBox.gutterTwips))
    ) {
      removeTblpPr = true;
    }
  }

  // Clamp table indent so negative or huge indents never push the table past margins/borders
  const hasNegativeTblInd = rawTblInd < 0;
  const safeTblInd = rawTblInd < 0
    ? 0
    : Math.min(rawTblInd, Math.floor(maxWidthTwips * 0.4));
  const availTableW = Math.max(720, maxWidthTwips - safeTblInd);

  // Read grid columns
  const gridColMatches = tblGridXml ? Array.from(tblGridXml.matchAll(/<w:gridCol\b[^>]*\/?>/g)) : [];
  const origGridCols = gridColMatches.map(m => readIntAttr(m[0], 'w:w', 0));
  const gridSum = origGridCols.reduce((a, b) => a + b, 0);

  // Measure widest row from direct cells (accounts for gridBefore / gridAfter / tcW)
  let maxRowWidthTwips = 0;
  let inferredCols: number[] = [];
  for (const row of rows) {
    const rowInner = row.xml.slice(row.openTagEnd - row.start, row.closeTagStart - row.start);
    const cells = findDirectBlocks(rowInner, 'w:tc');
    let rowSum = 0;
    const rowWidths: number[] = [];
    let allDxa = cells.length > 0;
    for (const cell of cells) {
      const cInner = cell.xml.slice(cell.openTagEnd - cell.start, cell.closeTagStart - cell.start);
      const tcPr = findDirectChildPropBlock(cInner, 'w:tcPr');
      const tcWTag = tcPr ? /<w:tcW\b[^>]*\/?>/.exec(tcPr.xml)?.[0] : undefined;
      const tcWType = tcWTag ? (readStrAttr(tcWTag, 'w:type') ?? 'dxa') : '';
      const tcWVal = tcWTag ? readIntAttr(tcWTag, 'w:w', 0) : 0;
      const spanTag = tcPr ? /<w:gridSpan\b[^>]*\/?>/.exec(tcPr.xml)?.[0] : undefined;
      const span = spanTag ? Math.max(1, readIntAttr(spanTag, 'w:val', 1)) : 1;
      if (tcWType === 'dxa' && tcWVal > 0) {
        rowSum += tcWVal;
        if (span === 1) rowWidths.push(tcWVal);
        else {
          allDxa = false;
        }
      } else if (tcWType === 'pct' && tcWVal > 0) {
        rowSum += Math.round((tcWVal / 5000) * maxWidthTwips);
        allDxa = false;
      } else {
        allDxa = false;
      }
    }
    if (rowSum > maxRowWidthTwips) maxRowWidthTwips = rowSum;
    if (allDxa && rowWidths.length > inferredCols.length) {
      inferredCols = rowWidths;
    }
  }

  const tblWDxa = tblWType === 'dxa' && tblWVal > 0
    ? tblWVal
    : (tblWType === 'pct' && tblWVal > 0 ? Math.round((tblWVal / 5000) * maxWidthTwips) : 0);
  const tblWPctOverflow = tblWType === 'pct' && tblWVal > 5000;
  const effectiveWidth = Math.max(tblWDxa, gridSum, maxRowWidthTwips);

  // Read table default cell horizontal margins (Word defaults to 108 dxa left + 108 dxa right)
  const tblCellMarBlock = findDirectBlocks(tblPrXml, 'w:tblCellMar')[0] ?? null;
  const tblCellMarParsed = readCellHorizMargins(tblCellMarBlock?.xml ?? null);
  const defaultPadL = tblCellMarParsed.hasLeft ? tblCellMarParsed.left : 108;
  const defaultPadR = tblCellMarParsed.hasRight ? tblCellMarParsed.right : 108;

  const shouldResizeTable =
    options.fitTables &&
    (effectiveWidth > availTableW || tblWPctOverflow || hasNegativeTblInd || removeTblpPr);

  let scale = 1;
  let newGridCols = origGridCols;
  let targetTableWidth = effectiveWidth > 0 ? Math.min(effectiveWidth, availTableW) : availTableW;

  if (shouldResizeTable) {
    if (removeTblpPr) {
      tblPrXml = removePropChild(tblPrXml, 'w:tblpPr');
    }

    if (effectiveWidth > availTableW) {
      scale = availTableW / effectiveWidth;
      targetTableWidth = availTableW;
    } else if (tblWPctOverflow) {
      scale = 5000 / tblWVal;
      targetTableWidth = availTableW;
    }

    if (origGridCols.length > 0 && (effectiveWidth > availTableW || tblWPctOverflow)) {
      newGridCols = scaleWidthsProportionally(origGridCols, targetTableWidth);
      let colIdx = 0;
      tblGridXml = tblGridXml.replace(/<w:gridCol\b[^>]*\/?>/g, () => {
        const w = newGridCols[colIdx++] ?? 180;
        return `<w:gridCol w:w="${w}"/>`;
      });
    } else if (origGridCols.length === 0 && inferredCols.length > 0 && (effectiveWidth > availTableW || tblWPctOverflow)) {
      newGridCols = scaleWidthsProportionally(inferredCols, targetTableWidth);
    }

    if (effectiveWidth > availTableW || tblWPctOverflow) {
      tblPrXml = upsertPropChild(tblPrXml, 'w:tblPr', 'w:tblW', `<w:tblW w:w="${targetTableWidth}" w:type="dxa"/>`, TBL_PR_ORDER);
      tblPrXml = upsertPropChild(tblPrXml, 'w:tblPr', 'w:tblLayout', '<w:tblLayout w:type="fixed"/>', TBL_PR_ORDER);
      // Explicit w:tblInd="0" keeps the outer left border flush with the left text margin
      // (without it, Word shifts left by left-cell-padding into the border gap).
      tblPrXml = upsertPropChild(tblPrXml, 'w:tblPr', 'w:tblInd', `<w:tblInd w:w="${safeTblInd}" w:type="dxa"/>`, TBL_PR_ORDER);

      if (tblCellMarBlock && scale < 1) {
        const avgCol = newGridCols.length > 0
          ? targetTableWidth / newGridCols.length
          : targetTableWidth / Math.max(1, inferredCols.length || 1);
        const scaledMar = scaleHorizMargins(tblCellMarBlock.xml, scale, Math.floor(avgCol * 0.4));
        tblPrXml = upsertPropChild(tblPrXml, 'w:tblPr', 'w:tblCellMar', scaledMar, TBL_PR_ORDER);
      }
    } else if (hasNegativeTblInd || (tblIndTag && rawTblInd !== safeTblInd)) {
      tblPrXml = upsertPropChild(tblPrXml, 'w:tblPr', 'w:tblInd', `<w:tblInd w:w="${safeTblInd}" w:type="dxa"/>`, TBL_PR_ORDER);
    }
  }

  // Re-read possibly scaled table default padding
  const effectiveTblMarBlock = findDirectBlocks(tblPrXml, 'w:tblCellMar')[0] ?? null;
  const effectiveTblMarParsed = readCellHorizMargins(effectiveTblMarBlock?.xml ?? null);
  const activeDefaultPadL = effectiveTblMarParsed.hasLeft ? effectiveTblMarParsed.left : defaultPadL;
  const activeDefaultPadR = effectiveTblMarParsed.hasRight ? effectiveTblMarParsed.right : defaultPadR;

  // Rebuild table inner XML preserving exact order of tblPr, tblGrid, rows, and any other elements
  const replacements: Array<{ start: number; end: number; xml: string }> = [];

  if (tblPrBlock) {
    if (tblPrXml !== tblPrBlock.xml) {
      replacements.push({ start: tblPrBlock.start, end: tblPrBlock.end, xml: tblPrXml });
    }
  } else if (shouldResizeTable) {
    replacements.push({ start: 0, end: 0, xml: tblPrXml });
  }

  if (tblGridBlock && tblGridXml !== tblGridBlock.xml) {
    replacements.push({ start: tblGridBlock.start, end: tblGridBlock.end, xml: tblGridXml });
  }

  for (const row of rows) {
    const rOpen = row.xml.slice(0, row.openTagEnd - row.start);
    const rInner = row.xml.slice(row.openTagEnd - row.start, row.closeTagStart - row.start);
    const rClose = row.xml.slice(row.closeTagStart - row.start);

    const trPrBlock = findDirectChildPropBlock(rInner, 'w:trPr');
    let trPrXml = trPrBlock?.xml ?? '';
    let colIdx = 0;

    if (trPrXml) {
      const gridBeforeTag = /<w:gridBefore\b[^>]*\/?>/.exec(trPrXml)?.[0];
      if (gridBeforeTag) colIdx += Math.max(0, readIntAttr(gridBeforeTag, 'w:val', 0));
      if (shouldResizeTable && scale < 1) {
        trPrXml = trPrXml.replace(/(<w:(?:wBefore|wAfter)\b[^>]*\bw:w=")(\d+)(")/g, (_, pre, v, suf) => {
          return `${pre}${Math.round(parseInt(v, 10) * scale)}${suf}`;
        });
      }
    }

    const cells = findDirectBlocks(rInner, 'w:tc');
    const rowReps: Array<{ start: number; end: number; xml: string }> = [];

    if (trPrBlock && trPrXml !== trPrBlock.xml) {
      rowReps.push({ start: trPrBlock.start, end: trPrBlock.end, xml: trPrXml });
    }

    for (const cell of cells) {
      const cOpen = cell.xml.slice(0, cell.openTagEnd - cell.start);
      const cInner = cell.xml.slice(cell.openTagEnd - cell.start, cell.closeTagStart - cell.start);
      const cClose = cell.xml.slice(cell.closeTagStart - cell.start);

      const tcPrBlock = findDirectChildPropBlock(cInner, 'w:tcPr');
      let tcPrXml = tcPrBlock?.xml ?? '<w:tcPr></w:tcPr>';

      const spanTag = /<w:gridSpan\b[^>]*\/?>/.exec(tcPrXml)?.[0];
      const span = spanTag ? Math.max(1, readIntAttr(spanTag, 'w:val', 1)) : 1;

      const tcWTag = /<w:tcW\b[^>]*\/?>/.exec(tcPrXml)?.[0];
      const origTcWType = tcWTag ? (readStrAttr(tcWTag, 'w:type') ?? 'dxa') : '';
      const origTcWVal = tcWTag ? readIntAttr(tcWTag, 'w:w', 0) : 0;

      // Determine exact width for this cell
      let cellWidthTwips = 0;
      if (newGridCols.length > 0 && colIdx + span <= newGridCols.length) {
        for (let s = 0; s < span; s++) {
          cellWidthTwips += newGridCols[colIdx + s];
        }
      } else if (origTcWType === 'dxa' && origTcWVal > 0) {
        cellWidthTwips = Math.max(180, Math.round(origTcWVal * scale));
      } else if (origTcWType === 'pct' && origTcWVal > 0) {
        cellWidthTwips = Math.max(180, Math.round((origTcWVal / 5000) * targetTableWidth));
      } else {
        cellWidthTwips = Math.max(180, Math.floor(targetTableWidth / Math.max(1, cells.length)));
      }
      colIdx += span;

      if (shouldResizeTable && (effectiveWidth > availTableW || tblWPctOverflow)) {
        tcPrXml = upsertPropChild(tcPrXml, 'w:tcPr', 'w:tcW', `<w:tcW w:w="${cellWidthTwips}" w:type="dxa"/>`, TC_PR_ORDER);

        const tcMarBlock = findDirectBlocks(tcPrXml, 'w:tcMar')[0] ?? null;
        if (tcMarBlock && scale < 1) {
          const scaledTcMar = scaleHorizMargins(tcMarBlock.xml, scale, Math.floor(cellWidthTwips * 0.45));
          tcPrXml = upsertPropChild(tcPrXml, 'w:tcPr', 'w:tcMar', scaledTcMar, TC_PR_ORDER);
        }
      }

      // Compute inner cell width for recursive nested tables / images
      const cellMarBlock = findDirectBlocks(tcPrXml, 'w:tcMar')[0] ?? null;
      const cellMarParsed = readCellHorizMargins(cellMarBlock?.xml ?? null);
      const padL = cellMarParsed.hasLeft ? cellMarParsed.left : activeDefaultPadL;
      const padR = cellMarParsed.hasRight ? cellMarParsed.right : activeDefaultPadR;
      const cellInnerWidth = Math.max(180, cellWidthTwips - padL - padR);

      // Process everything after tcPr (paragraphs & nested tables)
      const contentStart = tcPrBlock ? tcPrBlock.end : 0;
      const cellBody = cInner.slice(contentStart);
      const newCellBody = fitCellChildren(cellBody, cellInnerWidth, maxHeightTwips, contentBox, options);

      let rebuiltCellInner: string;
      if (tcPrBlock) {
        rebuiltCellInner = cInner.slice(0, tcPrBlock.start) + tcPrXml + newCellBody;
      } else if (shouldResizeTable && (effectiveWidth > availTableW || tblWPctOverflow)) {
        rebuiltCellInner = tcPrXml + newCellBody;
      } else {
        rebuiltCellInner = newCellBody;
      }

      const rebuiltCell = cOpen + rebuiltCellInner + cClose;
      if (rebuiltCell !== cell.xml) {
        rowReps.push({ start: cell.start, end: cell.end, xml: rebuiltCell });
      }
    }

    if (rowReps.length > 0) {
      rowReps.sort((a, b) => a.start - b.start);
      let newRInner = '';
      let rCursor = 0;
      for (const rep of rowReps) {
        newRInner += rInner.slice(rCursor, rep.start) + rep.xml;
        rCursor = rep.end;
      }
      newRInner += rInner.slice(rCursor);
      replacements.push({ start: row.start, end: row.end, xml: rOpen + newRInner + rClose });
    }
  }

  if (replacements.length === 0) return tableXml;

  replacements.sort((a, b) => a.start - b.start);
  let newInner = '';
  let cursor = 0;
  for (const rep of replacements) {
    newInner += inner.slice(cursor, rep.start) + rep.xml;
    cursor = rep.end;
  }
  newInner += inner.slice(cursor);

  return openTag + newInner + closeTag;
}

// ─── Public Entry Point ──────────────────────────────────────────────────────

/**
 * Fit a single top-level body XML node (`<w:p>`, `<w:tbl>`, etc.) inside
 * `contentBox` before inserting it into the template document.
 */
export function fitNodeToContentBox(
  xml: string,
  kind: 'paragraph' | 'table' | 'sectionBreak' | 'other',
  contentBox: ContentBox,
  options: LayoutFitOptions
): string {
  if (!options.fitImages && !options.fitTables) return xml;

  if (kind === 'table' || xml.trimStart().startsWith('<w:tbl')) {
    return fitTableElement(xml, contentBox.maxWidthTwips, contentBox.maxHeightTwips, contentBox, options);
  }

  if (kind === 'paragraph' && options.fitImages) {
    return fitParagraphImages(xml, contentBox.maxWidthTwips, contentBox.maxHeightTwips, contentBox, options);
  }

  // Fallback for "other" nodes (e.g. structured document tags <w:sdt>) that may wrap tables or images
  if (options.fitTables && xml.includes('<w:tbl')) {
    const tblBlocks = findDirectBlocks(xml, 'w:tbl');
    if (tblBlocks.length > 0) {
      let out = '';
      let cursor = 0;
      for (const b of tblBlocks) {
        out += xml.slice(cursor, b.start);
        out += fitTableElement(b.xml, contentBox.maxWidthTwips, contentBox.maxHeightTwips, contentBox, options);
        cursor = b.end;
      }
      out += xml.slice(cursor);
      xml = out;
    }
  }
  if (options.fitImages && (xml.includes('<w:drawing') || xml.includes('<w:pict'))) {
    xml = xml.replace(/<w:drawing\b[\s\S]*?<\/w:drawing>/g, (drw) =>
      fitDrawingElement(
        drw,
        options.maxImageWidthEmu && options.maxImageWidthEmu > 0
          ? Math.min(contentBox.maxWidthEmu, options.maxImageWidthEmu)
          : contentBox.maxWidthEmu,
        options.maxImageHeightEmu && options.maxImageHeightEmu > 0
          ? Math.min(contentBox.maxHeightEmu, options.maxImageHeightEmu)
          : contentBox.maxHeightEmu,
        options.minImageScale ?? 0.1,
        contentBox
      ).xml
    );
    xml = xml.replace(/<w:pict\b[\s\S]*?<\/w:pict>/g, (pict) =>
      fitVmlPictElement(
        pict,
        options.maxImageWidthEmu && options.maxImageWidthEmu > 0
          ? Math.min(contentBox.maxWidthEmu, options.maxImageWidthEmu)
          : contentBox.maxWidthEmu,
        options.maxImageHeightEmu && options.maxImageHeightEmu > 0
          ? Math.min(contentBox.maxHeightEmu, options.maxImageHeightEmu)
          : contentBox.maxHeightEmu,
        options.minImageScale ?? 0.1
      )
    );
  }

  return xml;
}
