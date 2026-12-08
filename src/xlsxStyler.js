/**
 * OOXML Excel (.xlsx) Styler for Individual Student Progress exports.
 * Post-processes a SheetJS-generated .xlsx ArrayBuffer/Uint8Array using JSZip
 * to apply Dixons Unity Academy styling, Red-Amber-Green (RAG) colour shading,
 * bold Forest Green headers, frozen panes (Header Row 1 + Student Column A),
 * and native Excel signed number formats — 100% client-side in the browser.
 */

import JSZip from 'jszip';

const STYLE = {
  DEFAULT: 0,
  HEADER_LEFT: 1,
  HEADER_CENTER: 2,
  STUDENT_CELL: 3,
  BODY_LEFT_WHITE: 4,
  BODY_LEFT_ZEBRA: 5,
  BODY_CENTER_WHITE: 6,
  BODY_CENTER_ZEBRA: 7,
  RAG_GREEN_CENTER: 8,
  RAG_AMBER_CENTER: 9,
  RAG_RED_CENTER: 10,
  RAG_GREEN_LEFT: 11,
  RAG_AMBER_LEFT: 12,
  RAG_RED_LEFT: 13,
  INFO_ACCENT_CENTER: 14,
  MUTED_CENTER_WHITE: 15,
  MUTED_CENTER_ZEBRA: 16,
  SUMMARY_BANNER: 17,
  SUMMARY_SECTION: 18,
  NUM_GRADE_GREEN: 19,
  NUM_GRADE_AMBER: 20,
  NUM_GRADE_RED: 21,
  NUM_PROG_GREEN: 22,
  NUM_PROG_AMBER: 23,
  NUM_PROG_RED: 24,
  HEADER_STUDENT: 25,
  INFO_ACCENT_LEFT: 26,
  SUMMARY_LABEL: 27
};

function buildStyledStylesXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="2">
    <numFmt numFmtId="164" formatCode="+0.0;-0.0;0.0"/>
    <numFmt numFmtId="165" formatCode="+0.00;-0.00;0.00"/>
  </numFmts>
  <fonts count="9">
    <font><sz val="11"/><color rgb="FF1F2937"/><name val="Calibri"/><family val="2"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>
    <font><b/><sz val="11"/><color rgb="FF142611"/><name val="Calibri"/><family val="2"/></font>
    <font><b/><sz val="11"/><color rgb="FF166534"/><name val="Calibri"/><family val="2"/></font>
    <font><b/><sz val="11"/><color rgb="FF92400E"/><name val="Calibri"/><family val="2"/></font>
    <font><b/><sz val="11"/><color rgb="FF991B1B"/><name val="Calibri"/><family val="2"/></font>
    <font><b/><sz val="11"/><color rgb="FF1E40AF"/><name val="Calibri"/><family val="2"/></font>
    <font><b/><sz val="13"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>
    <font><sz val="11"/><color rgb="FF6B7280"/><name val="Calibri"/><family val="2"/></font>
  </fonts>
  <fills count="11">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF23451E"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE9EFE9"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF8FAF8"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFDCFCE7"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFDBEAFE"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFDCE6DC"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="4">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFD1D5DB"/></left>
      <right style="thin"><color rgb="FFD1D5DB"/></right>
      <top style="thin"><color rgb="FFD1D5DB"/></top>
      <bottom style="thin"><color rgb="FFD1D5DB"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left style="thin"><color rgb="FF1B3617"/></left>
      <right style="thin"><color rgb="FF1B3617"/></right>
      <top style="thin"><color rgb="FF1B3617"/></top>
      <bottom style="medium"><color rgb="FF1B3617"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left style="thin"><color rgb="FFD1D5DB"/></left>
      <right style="medium"><color rgb="FF23451E"/></right>
      <top style="thin"><color rgb="FFD1D5DB"/></top>
      <bottom style="thin"><color rgb="FFD1D5DB"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="28">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="4" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="4" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="6" fillId="9" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="7" fillId="2" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="10" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="164" fontId="3" fillId="6" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="4" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="5" fillId="8" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="165" fontId="3" fillId="6" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="165" fontId="4" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="165" fontId="5" fillId="8" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="6" fillId="9" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
  <dxfs count="0"/>
  <tableStyles count="0" defaultTableStyle="TableStyleMedium9" defaultPivotStyle="PivotStyleMedium4"/>
</styleSheet>`;
}

function gradeRagStyle(gradeText, zebra) {
  const txt = String(gradeText ?? '').trim().toUpperCase();
  if (!txt || txt === 'NOT SAT' || txt === '—' || txt === 'N/A' || txt === 'X') {
    return zebra ? STYLE.MUTED_CENTER_ZEBRA : STYLE.MUTED_CENTER_WHITE;
  }
  if (txt === 'U') return STYLE.RAG_RED_CENTER;
  const doubleMatch = txt.match(/^([1-9])\s*[-–—]\s*([1-9])$/);
  const num = doubleMatch ? (Number(doubleMatch[1]) + Number(doubleMatch[2])) / 2 : parseFloat(txt);
  if (Number.isNaN(num)) return zebra ? STYLE.BODY_CENTER_ZEBRA : STYLE.BODY_CENTER_WHITE;
  if (num >= 5) return STYLE.RAG_GREEN_CENTER;
  if (num >= 4) return STYLE.RAG_AMBER_CENTER;
  return STYLE.RAG_RED_CENTER;
}

function buildDataSheetStyleMap(reportData) {
  const map = new Map();
  const cols = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O'];

  // Row 1: Bold Forest Green header row (Column A gets medium right border matching frozen pane)
  for (const col of cols) {
    if (col === 'A') map.set('A1', STYLE.HEADER_STUDENT);
    else if (col === 'O') map.set('O1', STYLE.HEADER_LEFT);
    else map.set(`${col}1`, STYLE.HEADER_CENTER);
  }

  const rows = reportData?.rows || [];
  rows.forEach((r, idx) => {
    const rowNum = idx + 2;
    const zebra = idx % 2 === 1;
    const bodyCenter = zebra ? STYLE.BODY_CENTER_ZEBRA : STYLE.BODY_CENTER_WHITE;
    const bodyLeft = zebra ? STYLE.BODY_LEFT_ZEBRA : STYLE.BODY_LEFT_WHITE;
    const mutedCenter = zebra ? STYLE.MUTED_CENTER_ZEBRA : STYLE.MUTED_CENTER_WHITE;

    // A: Frozen Student Name column — soft sage tint + bold dark text + medium green divider
    map.set(`A${rowNum}`, STYLE.STUDENT_CELL);

    // B, C: Baseline Class, Current Class
    map.set(`B${rowNum}`, bodyCenter);
    map.set(`C${rowNum}`, bodyCenter);

    // D: Class Changed
    map.set(`D${rowNum}`, r.classChanged ? STYLE.INFO_ACCENT_CENTER : mutedCenter);

    // E, F: Baseline Tier, Current Tier
    map.set(`E${rowNum}`, r.baselineTier ? bodyCenter : mutedCenter);
    map.set(`F${rowNum}`, r.currentTier ? bodyCenter : mutedCenter);

    // G: Tier Changed — RAG shaded by outcome when tier changed so teachers immediately spot improvers
    if (r.tierChanged) {
      if (r.bothSat && r.gradeChange > 0) map.set(`G${rowNum}`, STYLE.RAG_GREEN_CENTER);
      else if (r.bothSat && r.gradeChange < 0) map.set(`G${rowNum}`, STYLE.RAG_RED_CENTER);
      else map.set(`G${rowNum}`, STYLE.RAG_AMBER_CENTER);
    } else {
      map.set(`G${rowNum}`, mutedCenter);
    }

    // H, I: SEN Status, Disadvantaged
    map.set(`H${rowNum}`, r.sen && r.sen !== 'No SEN' ? STYLE.RAG_AMBER_CENTER : bodyCenter);
    map.set(`I${rowNum}`, r.disadvantaged === 'Yes' ? STYLE.RAG_AMBER_CENTER : bodyCenter);

    // J, K: Baseline Grade, Current Grade (RAG: 5+ Green, 4 Amber, <=3/U Red)
    map.set(`J${rowNum}`, gradeRagStyle(r.baselineGrade, zebra));
    map.set(`K${rowNum}`, gradeRagStyle(r.currentGrade, zebra));

    // L: Grade Change (Numeric signed + RAG)
    if (r.bothSat && r.gradeChange !== null) {
      if (r.gradeChange > 0) map.set(`L${rowNum}`, STYLE.NUM_GRADE_GREEN);
      else if (r.gradeChange < 0) map.set(`L${rowNum}`, STYLE.NUM_GRADE_RED);
      else map.set(`L${rowNum}`, STYLE.NUM_GRADE_AMBER);
    } else {
      map.set(`L${rowNum}`, mutedCenter);
    }

    // M: Progress Shift (Numeric signed + RAG)
    if (r.progressChange !== null && r.progressChange !== undefined && !Number.isNaN(Number(r.progressChange))) {
      const pVal = Number(r.progressChange);
      if (pVal > 0) map.set(`M${rowNum}`, STYLE.NUM_PROG_GREEN);
      else if (pVal < 0) map.set(`M${rowNum}`, STYLE.NUM_PROG_RED);
      else map.set(`M${rowNum}`, STYLE.NUM_PROG_AMBER);
    } else {
      map.set(`M${rowNum}`, mutedCenter);
    }

    // N: Movement
    if (r.movementDirection === 'improved') map.set(`N${rowNum}`, STYLE.RAG_GREEN_CENTER);
    else if (r.movementDirection === 'maintained') map.set(`N${rowNum}`, STYLE.RAG_AMBER_CENTER);
    else if (r.movementDirection === 'declined') map.set(`N${rowNum}`, STYLE.RAG_RED_CENTER);
    else map.set(`N${rowNum}`, mutedCenter);

    // O: Notes
    const notesLower = String(r.notesText || '').toLowerCase();
    if (notesLower.includes('dropped below 5')) map.set(`O${rowNum}`, STYLE.RAG_RED_LEFT);
    else if (notesLower.includes('reached 5+') || notesLower.includes('reached 7+')) map.set(`O${rowNum}`, STYLE.RAG_GREEN_LEFT);
    else if (notesLower.includes('tier:')) map.set(`O${rowNum}`, STYLE.INFO_ACCENT_LEFT);
    else map.set(`O${rowNum}`, bodyLeft);
  });

  return map;
}

function buildSummarySheetStyleMap() {
  const map = new Map();
  // Row 1: Title Banner
  map.set('A1', STYLE.SUMMARY_BANNER);
  map.set('B1', STYLE.SUMMARY_BANNER);

  // Metadata rows 2..5
  for (let r = 2; r <= 5; r++) {
    map.set(`A${r}`, STYLE.SUMMARY_LABEL);
    map.set(`B${r}`, r % 2 === 0 ? STYLE.BODY_LEFT_WHITE : STYLE.BODY_LEFT_ZEBRA);
  }

  // Row 7: Breakdown table header
  map.set('A7', STYLE.HEADER_LEFT);
  map.set('B7', STYLE.HEADER_CENTER);

  // Row 8: Total Matched Students (Exported)
  map.set('A8', STYLE.SUMMARY_LABEL);
  map.set('B8', STYLE.BODY_CENTER_WHITE);

  // Breakdown rows 9..15
  map.set('A9', STYLE.BODY_LEFT_WHITE);
  map.set('B9', STYLE.RAG_GREEN_CENTER); // Most Improved

  map.set('A10', STYLE.BODY_LEFT_ZEBRA);
  map.set('B10', STYLE.RAG_AMBER_CENTER); // Maintain

  map.set('A11', STYLE.BODY_LEFT_WHITE);
  map.set('B11', STYLE.RAG_RED_CENTER); // Decline

  map.set('A12', STYLE.BODY_LEFT_ZEBRA);
  map.set('B12', STYLE.RAG_GREEN_CENTER); // Reach Grade 5

  map.set('A13', STYLE.BODY_LEFT_WHITE);
  map.set('B13', STYLE.RAG_RED_CENTER); // Drop below Grade 5

  map.set('A14', STYLE.BODY_LEFT_ZEBRA);
  map.set('B14', STYLE.INFO_ACCENT_CENTER); // Changed tier (total)

  map.set('A15', STYLE.BODY_LEFT_WHITE);
  map.set('B15', STYLE.RAG_GREEN_CENTER); // Changed tier & improved

  return map;
}

function applyStylesAndFreezeToSheetXml(sheetXml, styleMap, { freezeColA = true, headerHeight = 28, bodyHeight = 21 } = {}) {
  let xml = sheetXml;

  // 1. Freeze Row 1 (and Column A on Sheet 1 so Student names stay fixed while scrolling)
  const frozenView = freezeColA
    ? '<sheetView workbookViewId="0"><pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/><selection pane="topRight" activeCell="B1" sqref="B1"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/><selection pane="bottomRight" activeCell="B2" sqref="B2"/></sheetView>'
    : '<sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView>';

  xml = xml.replace(/<sheetView\b[^>]*\/>|<sheetView\b[^>]*>[\s\S]*?<\/sheetView>/, frozenView);

  // 2. Apply clean row heights
  xml = xml.replace(/<row\s+r="(\d+)"([^>]*)>/g, (match, rowStr, rest) => {
    const rNum = parseInt(rowStr, 10);
    const cleanedRest = rest.replace(/\s+(?:ht|customHeight)="[^"]*"/g, '');
    const ht = rNum === 1 ? headerHeight : bodyHeight;
    return `<row r="${rNum}" ht="${ht}" customHeight="1"${cleanedRest}>`;
  });

  // 3. Apply style index s="..." to each cell based on styleMap
  xml = xml.replace(/<c\s+r="([A-Z]+\d+)"([^>]*?)(\/?)>/g, (match, ref, attrs, selfClose) => {
    const styleIdx = styleMap.get(ref);
    if (styleIdx === undefined) return match;
    const cleanedAttrs = attrs.replace(/\s+s="\d+"/, '');
    return `<c r="${ref}" s="${styleIdx}"${cleanedAttrs}${selfClose}>`;
  });

  return xml;
}

/**
 * Post-process a SheetJS-generated Individual Student Progress .xlsx binary
 * to add RAG colour shading, bold Forest Green headers, frozen Student column + header row,
 * and clean numeric formatting.
 *
 * @param {ArrayBuffer | Uint8Array | Buffer} xlsxBinary
 * @param {Object} reportData
 * @param {'blob' | 'uint8array' | 'nodebuffer'} [outputType='uint8array']
 */
export async function styleIndividualProgressXlsxBinary(xlsxBinary, reportData, outputType = 'uint8array') {
  const zip = await JSZip.loadAsync(xlsxBinary);

  // Replace xl/styles.xml with our standards-compliant RAG style sheet
  zip.file('xl/styles.xml', buildStyledStylesXml());

  // Style Sheet 1 ("Individual Progress") with frozen Header Row 1 + fixed Student Column A
  const sheet1File = zip.file('xl/worksheets/sheet1.xml');
  if (sheet1File) {
    const sheet1Xml = await sheet1File.async('string');
    const dataStyleMap = buildDataSheetStyleMap(reportData);
    zip.file(
      'xl/worksheets/sheet1.xml',
      applyStylesAndFreezeToSheetXml(sheet1Xml, dataStyleMap, {
        freezeColA: true,
        headerHeight: 28,
        bodyHeight: 21
      })
    );
  }

  // Style Sheet 2 ("Summary & Breakdown")
  const sheet2File = zip.file('xl/worksheets/sheet2.xml');
  if (sheet2File) {
    const sheet2Xml = await sheet2File.async('string');
    const summaryStyleMap = buildSummarySheetStyleMap();
    zip.file(
      'xl/worksheets/sheet2.xml',
      applyStylesAndFreezeToSheetXml(sheet2Xml, summaryStyleMap, {
        freezeColA: false,
        headerHeight: 28,
        bodyHeight: 21
      })
    );
  }

  return zip.generateAsync({
    type: outputType,
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    compression: 'DEFLATE'
  });
}
