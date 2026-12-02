/**
 * PowerPoint OOXML Sanitizer & Shared RAG Styling Helpers
 *
 * Fixes two PptxGenJS 4.x OOXML issues that cause Microsoft PowerPoint desktop to show
 * "PowerPoint found a problem with content... PowerPoint can attempt to repair the presentation":
 * 1. PptxGenJS emits an orphan 3rd <c:axId> inside 2D <c:barChart> elements that references
 *    a non-existent series axis. Removing unreferenced <c:axId> entries restores strict OOXML validity.
 * 2. PptxGenJS writes invalid `anchor="mid"` when `valign: 'mid'` is passed to table cells;
 *    OOXML DrawingML requires `anchor="ctr"` (t | ctr | b | just | dist).
 *
 * Also provides shared Green / Amber / Red RAG colour shading helpers for tables and cards.
 * Browser-only, in-memory only.
 */

import JSZip from 'jszip';

export const PPTX_COLORS = {
  darkGreen: '1E3A24',
  accentGreen: '2E6930',
  lightGreenTint: 'E9EFE9',
  headerBg: 'E9EFE9',
  headerText: '1E3A24',
  white: 'FFFFFF',
  zebraBg: 'F8FAFC',
  cardBg: 'F9FAFB',
  textDark: '111827',
  textBody: '374151',
  textMuted: '6B7280',
  borderGray: 'D1D5DB',
  ragGreen: '166534',
  ragGreenBg: 'DCFCE7',
  ragGreenBorder: '86EFAC',
  ragAmber: '92400E',
  ragAmberBg: 'FEF3C7',
  ragAmberBorder: 'FCD34D',
  ragRed: '991B1B',
  ragRedBg: 'FEE2E2',
  ragRedBorder: 'FCA5A5'
};

export const PPTX_FOOTER = 'Contains pupil data. Handle under the trust data protection policy.';

/**
 * Strip illegal XML 1.0 control characters so PowerPoint never rejects text nodes.
 */
export function stripIllegalXmlChars(str) {
  return String(str ?? '').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '');
}

/**
 * Resolve RAG styling palette for a numeric delta / movement value:
 * - Improved (> 0): Green
 * - Maintained (=== 0): Amber / Yellow
 * - Declined / Not improved (< 0): Red
 */
export function getRagTone(value, { inverse = false, neutralBand = 0 } = {}) {
  if (value === null || value === undefined || Number.isNaN(Number(value))) {
    return null;
  }
  const num = Number(value);
  const effective = inverse ? -num : num;
  if (effective > neutralBand) {
    return {
      tone: 'green',
      fill: PPTX_COLORS.ragGreenBg,
      color: PPTX_COLORS.ragGreen,
      border: PPTX_COLORS.ragGreenBorder
    };
  }
  if (effective < -neutralBand) {
    return {
      tone: 'red',
      fill: PPTX_COLORS.ragRedBg,
      color: PPTX_COLORS.ragRed,
      border: PPTX_COLORS.ragRedBorder
    };
  }
  return {
    tone: 'amber',
    fill: PPTX_COLORS.ragAmberBg,
    color: PPTX_COLORS.ragAmber,
    border: PPTX_COLORS.ragAmberBorder
  };
}

/**
 * Resolve RAG styling palette for percentage thresholds (e.g. QLA facility %, Attendance %, % Improved).
 */
export function getThresholdRagTone(value, { greenMin = 70, amberMin = 40 } = {}) {
  if (value === null || value === undefined || Number.isNaN(Number(value))) {
    return null;
  }
  const num = Number(value);
  if (num >= greenMin) {
    return {
      tone: 'green',
      fill: PPTX_COLORS.ragGreenBg,
      color: PPTX_COLORS.ragGreen,
      border: PPTX_COLORS.ragGreenBorder
    };
  }
  if (num >= amberMin) {
    return {
      tone: 'amber',
      fill: PPTX_COLORS.ragAmberBg,
      color: PPTX_COLORS.ragAmber,
      border: PPTX_COLORS.ragAmberBorder
    };
  }
  return {
    tone: 'red',
    fill: PPTX_COLORS.ragRedBg,
    color: PPTX_COLORS.ragRed,
    border: PPTX_COLORS.ragRedBorder
  };
}

/**
 * Build a styled PptxGenJS table header cell.
 */
export function makeHeaderCell(text, { align = 'left' } = {}) {
  return {
    text: stripIllegalXmlChars(text),
    options: {
      bold: true,
      color: PPTX_COLORS.headerText,
      fill: { color: PPTX_COLORS.headerBg },
      align,
      valign: 'middle'
    }
  };
}

/**
 * Build a standard PptxGenJS table body cell.
 */
export function makeBodyCell(text, { bold = false, align = 'left', fillColor = PPTX_COLORS.white, color = PPTX_COLORS.textDark } = {}) {
  return {
    text: stripIllegalXmlChars(text),
    options: {
      bold,
      color,
      fill: { color: fillColor },
      align,
      valign: 'middle'
    }
  };
}

/**
 * Build a RAG-shaded PptxGenJS table cell based on numeric improvement value
 * (> 0 = Green, === 0 = Amber, < 0 = Red).
 */
export function makeRagCell(text, numericValue, { inverse = false, neutralBand = 0, align = 'center', fallbackFill = PPTX_COLORS.white } = {}) {
  const rag = getRagTone(numericValue, { inverse, neutralBand });
  if (!rag) {
    return makeBodyCell(text, { align, fillColor: fallbackFill, color: PPTX_COLORS.textMuted });
  }
  return {
    text: stripIllegalXmlChars(text),
    options: {
      bold: true,
      color: rag.color,
      fill: { color: rag.fill },
      align,
      valign: 'middle'
    }
  };
}

/**
 * Build a RAG-shaded PptxGenJS table cell based on threshold cutoffs (greenMin / amberMin).
 */
export function makeThresholdRagCell(text, numericValue, { greenMin = 70, amberMin = 40, align = 'center', fallbackFill = PPTX_COLORS.white } = {}) {
  const rag = getThresholdRagTone(numericValue, { greenMin, amberMin });
  if (!rag) {
    return makeBodyCell(text, { align, fillColor: fallbackFill, color: PPTX_COLORS.textMuted });
  }
  return {
    text: stripIllegalXmlChars(text),
    options: {
      bold: true,
      color: rag.color,
      fill: { color: rag.fill },
      align,
      valign: 'middle'
    }
  };
}

/**
 * Fix orphan <c:axId> references inside chart XML produced by PptxGenJS 4.x.
 * Only keeps <c:axId val="..."/> entries inside chart plot elements whose axis ID is
 * actually defined by a <c:catAx>, <c:valAx>, <c:dateAx>, or <c:serAx> element.
 */
export function sanitizeChartXml(xml) {
  if (!xml || typeof xml !== 'string') return xml;

  const definedAxisIds = new Set();
  const axisBlockRegex = /<c:(?:catAx|valAx|dateAx|serAx)\b[\s\S]*?<c:axId\s+val="(\d+)"\s*\/>/g;
  let match;
  while ((match = axisBlockRegex.exec(xml)) !== null) {
    definedAxisIds.add(match[1]);
  }

  if (definedAxisIds.size === 0) return stripIllegalXmlChars(xml);

  // Clean orphan <c:axId> tags inside 2D/3D chart blocks (<c:barChart>, <c:lineChart>, etc.)
  const cleaned = xml.replace(
    /(<c:(?:barChart|lineChart|areaChart|scatterChart|radarChart)\b[\s\S]*?<\/c:(?:barChart|lineChart|areaChart|scatterChart|radarChart)>)/g,
    chartBlock =>
      chartBlock.replace(/<c:axId\s+val="(\d+)"\s*\/>/g, (tag, id) =>
        definedAxisIds.has(id) ? tag : ''
      )
  );

  return stripIllegalXmlChars(cleaned);
}

/**
 * Fix invalid OOXML attributes inside slide XML (e.g., anchor="mid" -> anchor="ctr").
 */
export function sanitizeSlideXml(xml) {
  if (!xml || typeof xml !== 'string') return xml;
  return stripIllegalXmlChars(xml).replace(/anchor="mid"/g, 'anchor="ctr"');
}

/**
 * Sanitize a PptxGenJS binary archive (ArrayBuffer / Uint8Array / Buffer) so Microsoft PowerPoint
 * opens it cleanly without triggering a repair prompt.
 */
export async function sanitizePptxBinary(binaryData, outputType = 'blob') {
  const zip = await JSZip.loadAsync(binaryData);

  const fileNames = Object.keys(zip.files);
  for (const name of fileNames) {
    if (zip.files[name].dir) continue;
    if (/^ppt\/charts\/chart\d+\.xml$/i.test(name)) {
      const xml = await zip.file(name).async('string');
      zip.file(name, sanitizeChartXml(xml));
    } else if (/^ppt\/slides\/slide\d+\.xml$/i.test(name)) {
      const xml = await zip.file(name).async('string');
      zip.file(name, sanitizeSlideXml(xml));
    } else if (/^ppt\/notesSlides\/notesSlide\d+\.xml$/i.test(name)) {
      const xml = await zip.file(name).async('string');
      zip.file(name, stripIllegalXmlChars(xml));
    }
  }

  return zip.generateAsync({
    type: outputType,
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
  });
}

/**
 * Write a sanitized PowerPoint presentation to a Node buffer (for testing) or browser Blob.
 */
export async function writeSanitizedPptx(pres, outputType = 'blob') {
  const raw = await pres.write({ outputType: outputType === 'nodebuffer' ? 'nodebuffer' : 'arraybuffer' });
  return sanitizePptxBinary(raw, outputType);
}

/**
 * Trigger a browser download of a sanitized .pptx presentation.
 */
export async function saveSanitizedPptx(pres, fileName) {
  const blob = await writeSanitizedPptx(pres, 'blob');
  const url = URL.createObjectURL(blob);
  try {
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
  } finally {
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }
  return fileName;
}
