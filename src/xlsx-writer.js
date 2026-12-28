import JSZip from 'jszip';
import { HEADERS } from './engine.js';

// Exact column widths matching the reference Excel template
const COL_WIDTHS = [
  17.89, // A 金矿
  38.33, // B 工程
  9.44,  // C 月进尺计划
  13.0,  // D 周进尺计划
  9.44,  // E 本周完成
  9.78,  // F 本周完成率
  9.25,  // G 本周超欠
  13.0,  // H 累计进度
  9.67,  // I 累计完成率
  13.0,  // J 剩余任务
  13.0,  // K 后期每天
  36.67, // L 异常原因
];

const COLS = 'ABCDEFGHIJKL';
const L_WIDTH_PX = COL_WIDTHS[11] * 7 + 5 - 3; // Exact match with weekly.py col_width_px()

function textPx(text, fontPt = 12.0) {
  const full = (fontPt * 96) / 72;
  let total = 0;
  for (const ch of String(text || '')) {
    total += ch.codePointAt(0) > 0x2e80 ? full : full / 2;
  }
  return total;
}

function neededHeight(text, widthPx = L_WIDTH_PX, unit = 15.6) {
  if (!text) return unit;
  const lines = Math.max(1, Math.ceil(textPx(text, 12.0) / widthPx));
  return Math.round(unit * lines * 10) / 10;
}

function escXml(s) {
  return String(s ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function numXml(v) {
  const f = Number(v);
  if (!Number.isFinite(f)) return '0';
  if (Number.isInteger(f)) return String(f);
  // Keep full double precision cleanly without floating dust
  const r = Math.round(f * 1e12) / 1e12;
  return String(r);
}

// Style indices in buildStylesXml() below:
//  0: default
//  1: title A1 (宋体 16 Bold, black, center/center wrap, full thin border)
//  2: title B1:K1 (宋体 11, top+bottom thin border)
//  3: title L1 (宋体 11, right+top+bottom thin border)
//  4: header A..E,G,H,J,K (黑体 12 Bold, 0.00_ , center/center wrap, full thin border)
//  5: header F,I (黑体 12 Bold, 0.00%, center/center wrap, full thin border)
//  6: header L (黑体 12 Regular, 0.00_ , center/center wrap, full thin border)
//  7: data A (宋体 11, @, center/center wrap, full thin border)
//  8: data A merged-continuation (宋体 11, General, left+right+bottom thin border)
//  9: data B (Times New Roman 12, black, @, center/center wrap, full thin border)
// 10: data C,H (Times New Roman 12, red, General, center/center wrap, full thin border)
// 11: data D,E,G,K (Times New Roman 12, red, 0.00_ , center/center, full thin border)
// 12: data F,I (Times New Roman 12, red, 0.00%, center/center, full thin border)
// 13: data J (Times New Roman 12, red, General, center/center, full thin border)
// 14: data L (仿宋 12, black, General, center/center wrap, full thin border)
// 15: sub A (宋体 11 Bold, red, @, center/center wrap, full thin border)
// 16: sub B merged-slave (宋体 11, full thin border)
// 17: sub C,D,E,G,K (Times New Roman 12 Bold, red, 0.00_ , center/center, full thin border)
// 18: sub F,I (Times New Roman 12 Bold, red, 0.00%, center/center, full thin border)
// 19: sub H,J (Times New Roman 12 Bold, red, General, center/center, full thin border)
// 20: sub L (宋体 11, black, 0.00_ , center/center wrap, full thin border)
const S = {
  TITLE_A: 1,
  TITLE_MID: 2,
  TITLE_L: 3,
  HDR_NUM: 4,
  HDR_PCT: 5,
  HDR_L: 6,
  DATA_A: 7,
  DATA_A_CONT: 8,
  DATA_B: 9,
  DATA_CH: 10,
  DATA_DEC: 11,
  DATA_PCT: 12,
  DATA_J: 13,
  DATA_L: 14,
  SUB_A: 15,
  SUB_B: 16,
  SUB_DEC: 17,
  SUB_PCT: 18,
  SUB_HJ: 19,
  SUB_L: 20,
};

function buildStylesXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1">
    <numFmt numFmtId="164" formatCode="0.00_ "/>
  </numFmts>
  <fonts count="9">
    <font><sz val="11"/><name val="宋体"/></font>
    <font><b/><sz val="16"/><name val="宋体"/></font>
    <font><b/><sz val="12"/><name val="黑体"/></font>
    <font><sz val="12"/><name val="黑体"/></font>
    <font><sz val="12"/><name val="Times New Roman"/></font>
    <font><sz val="12"/><color rgb="FFFF0000"/><name val="Times New Roman"/></font>
    <font><sz val="12"/><name val="仿宋"/></font>
    <font><b/><sz val="11"/><color rgb="FFFF0000"/><name val="宋体"/></font>
    <font><b/><sz val="12"/><color rgb="FFFF0000"/><name val="Times New Roman"/></font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <borders count="5">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color auto="1"/></left>
      <right style="thin"><color auto="1"/></right>
      <top style="thin"><color auto="1"/></top>
      <bottom style="thin"><color auto="1"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left/><right/>
      <top style="thin"><color auto="1"/></top>
      <bottom style="thin"><color auto="1"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left/>
      <right style="thin"><color auto="1"/></right>
      <top style="thin"><color auto="1"/></top>
      <bottom style="thin"><color auto="1"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left style="thin"><color auto="1"/></left>
      <right style="thin"><color auto="1"/></right>
      <top/>
      <bottom style="thin"><color auto="1"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="21">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="164" fontId="1" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="2" xfId="0" applyFont="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="3" xfId="0" applyFont="1" applyBorder="1"/>
    <xf numFmtId="164" fontId="2" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="10" fontId="2" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="164" fontId="3" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="49" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="4" xfId="0" applyFont="1" applyBorder="1"/>
    <xf numFmtId="49" fontId="4" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="5" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="164" fontId="5" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="10" fontId="5" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="6" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="49" fontId="7" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"/>
    <xf numFmtId="164" fontId="8" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="10" fontId="8" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>`;
}

export async function generateWeeklyXlsx(report) {
  const shared = [];
  const sharedIdx = new Map();
  let totalStrCount = 0;

  const intern = (txt) => {
    const s = String(txt ?? '');
    totalStrCount += 1;
    let idx = sharedIdx.get(s);
    if (idx === undefined) {
      idx = shared.length;
      sharedIdx.set(s, idx);
      shared.push(s);
    }
    return idx;
  };

  const cellStr = (ref, styleId, text) => {
    if (text === null || text === undefined || text === '') {
      return `<c r="${ref}" s="${styleId}"/>`;
    }
    return `<c r="${ref}" s="${styleId}" t="s"><v>${intern(text)}</v></c>`;
  };

  const cellNum = (ref, styleId, value) => {
    if (value === null || value === undefined || !Number.isFinite(Number(value))) {
      return `<c r="${ref}" s="${styleId}"/>`;
    }
    return `<c r="${ref}" s="${styleId}"><v>${numXml(value)}</v></c>`;
  };

  const cellFormula = (ref, styleId, formula, cachedVal) => {
    const fStr = String(formula).replace(/^=/, '');
    if (cachedVal !== null && cachedVal !== undefined && Number.isFinite(Number(cachedVal))) {
      return `<c r="${ref}" s="${styleId}"><f>${escXml(fStr)}</f><v>${numXml(cachedVal)}</v></c>`;
    }
    return `<c r="${ref}" s="${styleId}"><f>${escXml(fStr)}</f></c>`;
  };

  const rowXmls = [];
  const merges = [];
  const unitH = report.cfg?.row_height || 15.6;
  const gapRows = report.cfg?.gap_rows ?? 3;
  let curRow = 1;

  for (let si = 0; si < report.segments.length; si++) {
    const { tableModel } = report.segments[si];
    const pd = tableModel.periodDays;
    const ld = tableModel.leftDays;

    // 1. Title row (merged A..L)
    const rTitle = curRow++;
    const titleCells = [cellStr(`A${rTitle}`, S.TITLE_A, tableModel.title)];
    for (let c = 1; c <= 10; c++) titleCells.push(`<c r="${COLS[c]}${rTitle}" s="${S.TITLE_MID}"/>`);
    titleCells.push(`<c r="L${rTitle}" s="${S.TITLE_L}"/>`);
    rowXmls.push(`<row r="${rTitle}" ht="20.4" customHeight="1">${titleCells.join('')}</row>`);
    merges.push(`A${rTitle}:L${rTitle}`);

    // 2. Header row
    const rHead = curRow++;
    const hdrCells = HEADERS.map((h, i) => {
      const styleId = i === 11 ? S.HDR_L : (i === 5 || i === 8 ? S.HDR_PCT : S.HDR_NUM);
      return cellStr(`${COLS[i]}${rHead}`, styleId, h);
    });
    rowXmls.push(`<row r="${rHead}" ht="31.2" customHeight="1">${hdrCells.join('')}</row>`);

    // 3. Data & total rows — map model index -> Excel row number
    const rowNumOfIdx = new Map();
    const firstDataRow = curRow;
    tableModel.rows.forEach((_, idx) => rowNumOfIdx.set(idx, firstDataRow + idx));

    for (let idx = 0; idx < tableModel.rows.length; idx++) {
      const item = tableModel.rows[idx];
      const rr = curRow++;

      if (item.type === 'data') {
        const isFirstOfGroup = item.groupPos === 0;
        const aCell = isFirstOfGroup
          ? cellStr(`A${rr}`, S.DATA_A, item.mine)
          : `<c r="A${rr}" s="${S.DATA_A_CONT}"/>`;
        if (isFirstOfGroup && item.groupSize > 1) {
          merges.push(`A${rr}:A${rr + item.groupSize - 1}`);
        }
        const cells = [
          aCell,
          cellStr(`B${rr}`, S.DATA_B, item.name),
          cellNum(`C${rr}`, S.DATA_CH, item.plan),
          cellFormula(`D${rr}`, S.DATA_DEC, `C${rr}/${pd}*7`, item.d),
          cellNum(`E${rr}`, S.DATA_DEC, item.week),
          cellFormula(`F${rr}`, S.DATA_PCT, `E${rr}/D${rr}`, item.f),
          cellFormula(`G${rr}`, S.DATA_DEC, `E${rr}-D${rr}`, item.g),
          cellNum(`H${rr}`, S.DATA_CH, item.cum),
          cellFormula(`I${rr}`, S.DATA_PCT, `H${rr}/C${rr}`, item.i),
          cellFormula(`J${rr}`, S.DATA_J, `C${rr}-H${rr}`, item.j),
          cellFormula(`K${rr}`, S.DATA_DEC, `J${rr}/${ld}`, item.k),
          cellStr(`L${rr}`, S.DATA_L, item.reasonTxt),
        ];
        const h = item.reasonTxt ? Math.max(unitH, neededHeight(item.reasonTxt, L_WIDTH_PX, unitH)) : unitH;
        rowXmls.push(`<row r="${rr}" ht="${h}" customHeight="1">${cells.join('')}</row>`);
      } else {
        let cF, eF, hF;
        if (item.type === 'mine_sub') {
          const r1 = rowNumOfIdx.get(item.rangeStart);
          const r2 = rowNumOfIdx.get(item.rangeEnd);
          if (r1 === r2) {
            cF = `C${r1}`;
            eF = `E${r1}`;
            hF = `H${r1}`;
          } else {
            cF = `SUM(C${r1}:C${r2})`;
            eF = `SUM(E${r1}:E${r2})`;
            hF = `SUM(H${r1}:H${r2})`;
          }
        } else {
          const srcRows = item.sourceIndices.map((i) => rowNumOfIdx.get(i));
          cF = srcRows.map((x) => `C${x}`).join('+');
          eF = srcRows.map((x) => `E${x}`).join('+');
          hF = srcRows.map((x) => `H${x}`).join('+');
        }
        const cells = [
          cellStr(`A${rr}`, S.SUB_A, item.label),
          `<c r="B${rr}" s="${S.SUB_B}"/>`,
          cellFormula(`C${rr}`, S.SUB_DEC, cF, item.plan),
          cellFormula(`D${rr}`, S.SUB_DEC, `C${rr}/${pd}*7`, item.d),
          cellFormula(`E${rr}`, S.SUB_DEC, eF, item.week),
          cellFormula(`F${rr}`, S.SUB_PCT, `E${rr}/D${rr}`, item.f),
          cellFormula(`G${rr}`, S.SUB_DEC, `E${rr}-D${rr}`, item.g),
          cellFormula(`H${rr}`, S.SUB_HJ, hF, item.cum),
          cellFormula(`I${rr}`, S.SUB_PCT, `H${rr}/C${rr}`, item.i),
          cellFormula(`J${rr}`, S.SUB_HJ, `C${rr}-H${rr}`, item.j),
          cellFormula(`K${rr}`, S.SUB_DEC, `J${rr}/${ld}`, item.k),
          `<c r="L${rr}" s="${S.SUB_L}"/>`,
        ];
        merges.push(`A${rr}:B${rr}`);
        rowXmls.push(`<row r="${rr}" ht="${unitH}" customHeight="1">${cells.join('')}</row>`);
      }
    }

    if (si < report.segments.length - 1) {
      curRow += gapRows;
    }
  }

  const lastRow = Math.max(1, curRow - 1);
  const colsXml = COL_WIDTHS.map(
    (w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`
  ).join('');
  const mergesXml = merges.length
    ? `<mergeCells count="${merges.length}">${merges.map((m) => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>`
    : '';

  const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:L${lastRow}"/>
  <sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="15.6"/>
  <cols>${colsXml}</cols>
  <sheetData>${rowXmls.join('')}</sheetData>
  ${mergesXml}
  <pageMargins left="0.75" right="0.75" top="1" bottom="1" header="0.5" footer="0.5"/>
  <pageSetup paperSize="9" orientation="landscape"/>
</worksheet>`;

  const sstXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${totalStrCount}" uniqueCount="${shared.length}">${shared.map((s) => `<si><t xml:space="preserve">${escXml(s)}</t></si>`).join('')}</sst>`;

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

  const wbXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>`;

  const wbRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>`;

  // Pack in viewer-friendly order ([Content_Types].xml first!)
  const zip = new JSZip();
  zip.file('[Content_Types].xml', contentTypesXml);
  zip.file('_rels/.rels', rootRelsXml);
  zip.file('xl/workbook.xml', wbXml);
  zip.file('xl/_rels/workbook.xml.rels', wbRelsXml);
  zip.file('xl/styles.xml', buildStylesXml());
  zip.file('xl/sharedStrings.xml', sstXml);
  zip.file('xl/worksheets/sheet1.xml', sheetXml);

  return zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}
