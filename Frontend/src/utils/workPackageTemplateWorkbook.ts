import { zipSync } from 'fflate'

export type WorkPackageTemplateExistingRow = {
  id: string
  name: string
  description: string
  type: 'resource' | 'service'
  startDate: string // YYYY-MM-DD
  endDate: string // YYYY-MM-DD
  serviceName: string
  unitQuantity: string
}

export type WorkPackageTemplateInput = {
  projectId: string
  projectName?: string
  customer?: string
  manager?: string
  projectStartDate: string // YYYY-MM-DD
  projectEndDate: string // YYYY-MM-DD
  existingWorkPackages: WorkPackageTemplateExistingRow[]
  serviceOptions: Array<{ code: string; name: string }>
}

export type WorkPackageResultExportRow = {
  workPackageId: string
  type: 'resource' | 'service' | ''
  rawType?: string
  name: string
  description: string
  startDate: string
  endDate: string
  service: string
  unitQuantity: string
  status: string
  reason: string
  isExisting?: boolean
}

const enc = new TextEncoder()

const WP_TYPE_RESOURCE = 'Resource Based (Time)'
const WP_TYPE_SERVICE = 'Service Based (Unit)'
const MAX_UPLOAD_ROWS = 200

function escXml(value: unknown): string {
  return String(value ?? '')
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&apos;')
}

function colLetter(index0: number): string {
  let n = index0 + 1
  let out = ''
  while (n > 0) {
    const r = (n - 1) % 26
    out = String.fromCharCode(65 + r) + out
    n = Math.floor((n - 1) / 26)
  }
  return out
}

function parseIsoDateParts(iso: string): { year: number; month: number; day: number } | null {
  const m = String(iso || '').trim().match(/^(\d{4})-(\d{2})-(\d{2})$/)
  if (!m) return null
  const year = Number(m[1])
  const month = Number(m[2])
  const day = Number(m[3])
  if (month < 1 || month > 12 || day < 1 || day > 31) return null
  const check = new Date(Date.UTC(year, month - 1, day))
  if (check.getUTCFullYear() !== year || check.getUTCMonth() !== month - 1 || check.getUTCDate() !== day) return null
  return { year, month, day }
}

/** Converts YYYY-MM-DD into Excel's 1900-system serial date integer (timezone-safe UTC). */
function isoToExcelSerial(iso: string): number | null {
  const parts = parseIsoDateParts(iso)
  if (!parts) return null
  const utcMs = Date.UTC(parts.year, parts.month - 1, parts.day)
  const epochMs = Date.UTC(1899, 11, 30) // Excel epoch with 1900 leap-year bug offset
  return Math.round((utcMs - epochMs) / 86400000)
}

function formatDisplayDate(iso: string): string {
  const parts = parseIsoDateParts(iso)
  if (!parts) return iso || '—'
  return `${String(parts.day).padStart(2, '0')}/${String(parts.month).padStart(2, '0')}/${parts.year}`
}

function dateFormula(iso: string, fallback: { year: number; month: number; day: number }): string {
  const p = parseIsoDateParts(iso) || fallback
  return `DATE(${p.year},${p.month},${p.day})`
}

function formatQuantityNumber(raw: string): number | null {
  const text = String(raw || '').trim()
  if (!text) return null
  const n = Number(text)
  return Number.isFinite(n) && n > 0 ? n : null
}

function strCell(ref: string, value: string, styleIdx: number): string {
  if (!value) return `<c r="${ref}" s="${styleIdx}"/>`
  return `<c r="${ref}" s="${styleIdx}" t="inlineStr"><is><t xml:space="preserve">${escXml(value)}</t></is></c>`
}

function numCell(ref: string, value: number | null, styleIdx: number): string {
  if (value === null || !Number.isFinite(value)) return `<c r="${ref}" s="${styleIdx}"/>`
  return `<c r="${ref}" s="${styleIdx}"><v>${value}</v></c>`
}

function dateCell(ref: string, iso: string, styleIdx: number): string {
  const serial = isoToExcelSerial(iso)
  if (serial === null) return strCell(ref, iso, styleIdx)
  return `<c r="${ref}" s="${styleIdx}"><v>${serial}</v></c>`
}

function buildStylesXml(): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1">
    <numFmt numFmtId="164" formatCode="dd-mmm-yyyy"/>
  </numFmts>
  <fonts count="10">
    <font><sz val="11"/><color rgb="FF111827"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><sz val="11"/><color rgb="FF4B5563"/><name val="Calibri"/></font>
    <font><b/><sz val="13"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><sz val="10"/><color rgb="FF1F2937"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF1F4E78"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF1E4620"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF374151"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF9C0006"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF7F6000"/><name val="Calibri"/></font>
  </fonts>
  <fills count="11">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF17365D"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF7F7F7"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEDF7F6"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFDF8E7"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEEF4FB"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFCE4D6"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE2F0D9"/></patternFill></fill>
  </fills>
  <borders count="3">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFBFBFBF"/></left>
      <right style="thin"><color rgb="FFBFBFBF"/></right>
      <top style="thin"><color rgb="FFBFBFBF"/></top>
      <bottom style="thin"><color rgb="FFBFBFBF"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left style="thin"><color rgb="FFD1D5DB"/></left>
      <right style="thin"><color rgb="FFD1D5DB"/></right>
      <top style="thin"><color rgb="FFD1D5DB"/></top>
      <bottom style="thin"><color rgb="FFD1D5DB"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="24">
    <!-- 0: Default unlocked -->
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>
    <!-- 1: Header Navy (locked) -->
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <!-- 2: Gray Locked Text (existing A,F,G,H & new H) -->
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="left" vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <!-- 3: Gray Locked Quantity (existing Service G - clean General format, no trailing dot) -->
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="1"/></xf>
    <!-- 4: Existing Resource Editable Text (B,C) -->
    <xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="left" vertical="center" wrapText="1"/><protection locked="0"/></xf>
    <!-- 5: Existing Resource Editable Date (D,E) -->
    <xf numFmtId="164" fontId="0" fillId="4" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="0"/></xf>
    <!-- 6: Existing Service Editable Text (B,C) -->
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="left" vertical="center" wrapText="1"/><protection locked="0"/></xf>
    <!-- 7: Existing Service Editable Date (D,E) -->
    <xf numFmtId="164" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="0"/></xf>
    <!-- 8: New Row Editable Text (A,B,C,F) -->
    <xf numFmtId="0" fontId="0" fillId="0" borderId="2" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="left" vertical="center" wrapText="1"/><protection locked="0"/></xf>
    <!-- 9: New Row Editable Date (D,E) -->
    <xf numFmtId="164" fontId="0" fillId="0" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="0"/></xf>
    <!-- 10: New Row Editable Quantity (G - clean General format, no trailing dot) -->
    <xf numFmtId="0" fontId="0" fillId="0" borderId="2" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="0"/></xf>
    <!-- 11: Legend Title Banner -->
    <xf numFmtId="0" fontId="3" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <!-- 12: Legend Subtitle / Info -->
    <xf numFmtId="0" fontId="4" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <!-- 13: Legend Section Header -->
    <xf numFmtId="0" fontId="1" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <!-- 14: Legend Body Cell -->
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <!-- 15: Legend Swatch Light Aqua (Resource Based) -->
    <xf numFmtId="0" fontId="5" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <!-- 16: Legend Swatch Light Yellow (Service Based) -->
    <xf numFmtId="0" fontId="9" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <!-- 17: Legend Swatch Light White (Locked) -->
    <xf numFmtId="0" fontId="7" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <!-- 18: Result Status Success / Updated (locked, soft green) -->
    <xf numFmtId="0" fontId="6" fillId="10" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="1"/></xf>
    <!-- 19: Result Status Failed (locked) -->
    <xf numFmtId="0" fontId="8" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="1"/></xf>
    <!-- 20: Result Status Unknown / Not attempted (locked) -->
    <xf numFmtId="0" fontId="9" fillId="9" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="1"/></xf>
    <!-- 21: Result Reason Text (locked, light white #F7F7F7) -->
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="left" vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <!-- 22: Light White Locked Date (Result sheet succeeded/unchanged rows D,E) -->
    <xf numFmtId="164" fontId="2" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="1"/></xf>
    <!-- 23: Service Based Editable Quantity (fillId 5 Light Yellow, right aligned) -->
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="0"/></xf>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
  <dxfs count="4">
    <!-- dxfId 0: Service Based (Unit) Ultra-Light Yellow (#FDF8E7) -->
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFDF8E7"/><bgColor rgb="FFFDF8E7"/></patternFill></fill></dxf>
    <!-- dxfId 1: Resource Based (Time) Ultra-Light Aqua (#EDF7F6) -->
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFEDF7F6"/><bgColor rgb="FFEDF7F6"/></patternFill></fill></dxf>
    <!-- dxfId 2: Invalid Date Warning Red (End Date < Start Date) -->
    <dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>
    <!-- dxfId 3: Disabled / Not Applicable Light White #F7F7F7 (Resource Based F:G) -->
    <dxf><font><color rgb="FF6B7280"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFF7F7F7"/><bgColor rgb="FFF7F7F7"/></patternFill></fill></dxf>
  </dxfs>
</styleSheet>`
}

function buildDropdownValuesSheetXml(serviceNames: string[], projectDateSerials: number[]): string {
  const rows: string[] = []
  rows.push(`<row r="1" ht="22" customHeight="1">${strCell('A1', 'Work Package Types', 1)}${strCell('B1', 'Services', 1)}${strCell('C1', 'Project Dates (DD-MM-YYYY)', 1)}${strCell('D1', 'Not Applicable', 1)}</row>`)
  const maxRows = Math.max(2, serviceNames.length, projectDateSerials.length)
  for (let i = 0; i < maxRows; i += 1) {
    const r = i + 2
    const typeVal = i === 0 ? WP_TYPE_RESOURCE : i === 1 ? WP_TYPE_SERVICE : ''
    const svcVal = serviceNames[i] || ''
    const dateSerial = projectDateSerials[i]
    rows.push(`<row r="${r}">${typeVal ? strCell(`A${r}`, typeVal, 0) : ''}${svcVal ? strCell(`B${r}`, svcVal, 0) : ''}${dateSerial !== undefined ? numCell(`C${r}`, dateSerial, 9) : ''}</row>`)
  }
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:D${maxRows + 1}"/>
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="18"/>
  <cols>
    <col min="1" max="1" width="26" customWidth="1"/>
    <col min="2" max="2" width="36" customWidth="1"/>
    <col min="3" max="3" width="24" customWidth="1"/>
    <col min="4" max="4" width="16" customWidth="1"/>
  </cols>
  <sheetData>${rows.join('')}</sheetData>
</worksheet>`
}

function buildLegendSheetXml(input: WorkPackageTemplateInput): string {
  const startDisp = formatDisplayDate(input.projectStartDate)
  const endDisp = formatDisplayDate(input.projectEndDate)
  const existingCount = input.existingWorkPackages.length
  const colAWidth = 24
  const colBWidth = 30
  const colCWidth = 96
  const colDWidth = 6
  const legendRowHeight = (cells: Array<[string, number]>, minHeight = 20) => {
    const maxLines = cells.reduce((max, [text, width]) => {
      const clean = String(text || '').trim()
      if (!clean) return max
      const charsPerLine = Math.max(14, Math.floor(width * 0.92))
      const lines = clean.split(/\r?\n/).reduce((sum, seg) => sum + Math.max(1, Math.ceil(seg.trim().length / charsPerLine)), 0)
      return Math.max(max, lines)
    }, 1)
    return Math.max(minHeight, maxLines * 15 + 8)
  }
  const rows: string[] = []

  const subtitle = `Existing work packages for this project are pre-loaded in "Upload Data". Light-white cells are locked (read-only). Edit Name, Description, Duration Start Date, Duration End Date (and Quantity for Service Based rows) on existing rows, or add new rows below them. (Project: ${input.projectId || 'Current Project'})`
  rows.push(`<row r="1" ht="30" customHeight="1">${strCell('A1', 'CUSTOMER PROJECT – WORK PACKAGE UPLOAD TEMPLATE', 11)}${strCell('B1', '', 11)}${strCell('C1', '', 11)}${strCell('D1', '', 11)}</row>`)
  rows.push(`<row r="2" ht="${legendRowHeight([[subtitle, colAWidth + colBWidth + colCWidth + colDWidth]], 30)}" customHeight="1">${strCell('A2', subtitle, 12)}${strCell('B2', '', 12)}${strCell('C2', '', 12)}${strCell('D2', '', 12)}</row>`)

  rows.push(`<row r="4" ht="24" customHeight="1">${strCell('A4', 'Project Details', 13)}${strCell('B4', 'Value', 13)}${strCell('C4', 'Rule', 13)}${strCell('D4', '', 13)}</row>`)
  const projectInfo: Array<[string, string, string]> = [
    ['Project ID', input.projectId || '—', 'Live SAP project linked to this template'],
    ['Project Name', input.projectName || '—', 'Current project name'],
    ['Customer', input.customer || '—', 'Project customer'],
    ['Project Manager', input.manager || '—', 'Assigned project manager'],
    ['Project Duration', `${startDisp} to ${endDisp}`, 'All work package Start and End dates must fall within this range'],
    ['Existing Work Packages', String(existingCount), 'Pre-loaded on rows 2..' + (existingCount > 0 ? String(existingCount + 1) : 'none') + ' of Upload Data'],
  ]
  projectInfo.forEach(([label, val, rule], idx) => {
    const r = 5 + idx
    const ht = legendRowHeight([[label, colAWidth], [val, colBWidth], [rule, colCWidth]], 24)
    rows.push(`<row r="${r}" ht="${ht}" customHeight="1">${strCell(`A${r}`, label, 14)}${strCell(`B${r}`, val, 14)}${strCell(`C${r}`, rule, 14)}${strCell(`D${r}`, '', 14)}</row>`)
  })

  rows.push(`<row r="12" ht="24" customHeight="1">${strCell('A12', 'Colour', 13)}${strCell('B12', 'Meaning', 13)}${strCell('C12', 'Editable / Locked Columns in Upload Data', 13)}${strCell('D12', '', 13)}</row>`)
  const colorGuide: Array<[number, string, number, string, string]> = [
    [13, 'Light Aqua', 15, WP_TYPE_RESOURCE, 'New rows: A:E highlighted light aqua; Service (F) and Quantity (G) are light white and blocked. Existing rows: B:E editable.'],
    [14, 'Light Yellow', 16, WP_TYPE_SERVICE, 'New rows: A:G highlighted light yellow (Service dropdown & Quantity enabled and required). Existing rows: B:E and Quantity (G) editable.'],
    [15, 'Light White (Locked)', 17, 'Read-Only / Not Applicable', 'Existing Resource rows: A, F, G, H locked. Existing Service rows: A, F, H locked (Quantity G is editable). New Resource Based rows: F, G, H blocked.'],
  ]
  colorGuide.forEach(([r, label, swatchStyle, meaning, desc]) => {
    const ht = legendRowHeight([[label, colAWidth], [meaning, colBWidth], [desc, colCWidth]], 28)
    rows.push(`<row r="${r}" ht="${ht}" customHeight="1">${strCell(`A${r}`, label, swatchStyle)}${strCell(`B${r}`, meaning, 14)}${strCell(`C${r}`, desc, 14)}${strCell(`D${r}`, '', 14)}</row>`)
  })

  rows.push(`<row r="17" ht="24" customHeight="1">${strCell('A17', 'Column', 13)}${strCell('B17', 'Field Name', 13)}${strCell('C17', 'Validation & Rules', 13)}${strCell('D17', '', 13)}</row>`)
  const fieldRules: Array<[string, string, string]> = [
    ['Col A', 'Work Package Type', 'Required for new rows. Choose "Resource Based (Time)" or "Service Based (Unit)" from dropdown. Locked for existing rows.'],
    ['Col B', 'Name', 'Required. Editable for both existing and new work packages. Duplicate new names are not allowed.'],
    ['Col C', 'Description', 'Optional. Editable for both existing and new work packages.'],
    ['Col D', 'Duration Start Date', `Required (enter in DD-MMM-YYYY format, e.g. 25-Dec-2026, or YYYY-MM-DD). Must be between ${startDisp} and ${endDisp}, on or before End Date.`],
    ['Col E', 'Duration End Date', `Required (enter in DD-MMM-YYYY format, e.g. 25-Dec-2026, or YYYY-MM-DD). Must be between Start Date and ${endDisp} (highlighted RED if before Start Date).`],
    ['Col F', 'Service', 'Enabled ONLY for new Service Based (Unit) rows (live SAP service list). Blocked and grayed out for Resource Based rows. Locked for existing rows.'],
    ['Col G', 'Quantity', 'Enabled for Service Based (Unit) rows — both new and existing (positive number, max 3 decimal places). Blocked and locked for Resource Based rows.'],
    ['Col H', 'Work Package ID', 'Read-only. Populated for existing SAP work packages; left blank for new rows (auto-assigned by SAP on upload).'],
  ]
  fieldRules.forEach(([col, field, rule], idx) => {
    const r = 18 + idx
    const ht = legendRowHeight([[col, colAWidth], [field, colBWidth], [rule, colCWidth]], 26)
    rows.push(`<row r="${r}" ht="${ht}" customHeight="1">${strCell(`A${r}`, col, 14)}${strCell(`B${r}`, field, 14)}${strCell(`C${r}`, rule, 14)}${strCell(`D${r}`, '', 14)}</row>`)
  })

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:D25"/>
  <sheetViews><sheetView showGridLines="0" workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="20"/>
  <cols>
    <col min="1" max="1" width="${colAWidth}" customWidth="1"/>
    <col min="2" max="2" width="${colBWidth}" customWidth="1"/>
    <col min="3" max="3" width="${colCWidth}" customWidth="1"/>
    <col min="4" max="4" width="${colDWidth}" customWidth="1"/>
  </cols>
  <sheetData>${rows.join('')}</sheetData>
  <mergeCells count="2">
    <mergeCell ref="A1:D1"/>
    <mergeCell ref="A2:D2"/>
  </mergeCells>
</worksheet>`
}

function buildSampleDataSheetXml(input: WorkPackageTemplateInput): string {
  const startIso = input.projectStartDate || '2026-12-01'
  const endIso = input.projectEndDate || '2027-12-31'
  const sampleService = input.serviceOptions[0]?.name || input.serviceOptions[0]?.code || 'End Points'
  const projPrefix = (input.projectId || 'PRJ0001').trim()

  const headers = [
    'Work Package Type',
    'Name',
    'Description',
    'Duration Start Date',
    'Duration End Date',
    'Service',
    'Quantity',
    'Work Package ID',
  ]
  const headerCells = headers.map((h, i) => strCell(`${colLetter(i)}1`, h, 1)).join('')

  const r2Name = 'Developer (Existing - Editable)'
  const r2Desc = 'Existing resource work package example'
  const row2 = [
    strCell('A2', WP_TYPE_RESOURCE, 2),
    strCell('B2', r2Name, 4),
    strCell('C2', r2Desc, 4),
    dateCell('D2', startIso, 5),
    dateCell('E2', endIso, 5),
    strCell('F2', '', 2),
    strCell('G2', '', 2),
    strCell('H2', `${projPrefix}.1.1`, 2),
  ].join('')

  const r3Name = 'Managed Service (Existing - Editable)'
  const r3Desc = 'Existing service work package example'
  const row3 = [
    strCell('A3', WP_TYPE_SERVICE, 2),
    strCell('B3', r3Name, 6),
    strCell('C3', r3Desc, 6),
    dateCell('D3', startIso, 7),
    dateCell('E3', endIso, 7),
    strCell('F3', sampleService, 2),
    numCell('G3', 100, 23),
    strCell('H3', `${projPrefix}.1.2`, 2),
  ].join('')

  const r4Name = 'QA Automation (New)'
  const r4Desc = 'New resource work package - leave Col H blank'
  const row4 = [
    strCell('A4', WP_TYPE_RESOURCE, 4),
    strCell('B4', r4Name, 4),
    strCell('C4', r4Desc, 4),
    dateCell('D4', startIso, 5),
    dateCell('E4', endIso, 5),
    strCell('F4', '', 2),
    strCell('G4', '', 2),
    strCell('H4', '', 2),
  ].join('')

  const r5Name = 'Cloud Support (New)'
  const r5Desc = 'New service work package - leave Col H blank'
  const row5 = [
    strCell('A5', WP_TYPE_SERVICE, 6),
    strCell('B5', r5Name, 6),
    strCell('C5', r5Desc, 6),
    dateCell('D5', startIso, 7),
    dateCell('E5', endIso, 7),
    strCell('F5', sampleService, 6),
    numCell('G5', 50, 23),
    strCell('H5', '', 2),
  ].join('')

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:H5"/>
  <sheetViews>
    <sheetView showGridLines="0" workbookViewId="0">
      <pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>
      <selection pane="bottomLeft" activeCell="A2" sqref="A2"/>
    </sheetView>
  </sheetViews>
  <sheetFormatPr defaultRowHeight="22"/>
  <cols>
    <col min="1" max="1" width="30" customWidth="1"/>
    <col min="2" max="2" width="34" customWidth="1"/>
    <col min="3" max="3" width="44" customWidth="1"/>
    <col min="4" max="5" width="22" customWidth="1"/>
    <col min="6" max="6" width="28" customWidth="1"/>
    <col min="7" max="7" width="16" customWidth="1"/>
    <col min="8" max="8" width="22" customWidth="1"/>
  </cols>
  <sheetData>
    <row r="1" ht="30" customHeight="1">${headerCells}</row>
    <row r="2" ht="22" customHeight="1">${row2}</row>
    <row r="3" ht="22" customHeight="1">${row3}</row>
    <row r="4" ht="22" customHeight="1">${row4}</row>
    <row r="5" ht="22" customHeight="1">${row5}</row>
  </sheetData>
  <autoFilter ref="A1:H5"/>
</worksheet>`
}

function buildUploadDataSheetXml(input: WorkPackageTemplateInput, serviceCount: number): string {
  const existing = input.existingWorkPackages
  const existingCount = existing.length
  const totalRows = Math.max(MAX_UPLOAD_ROWS, existingCount + 100)
  const newStartRow = existingCount + 2
  const hasServices = serviceCount > 0

  const startDisp = formatDisplayDate(input.projectStartDate)
  const endDisp = formatDisplayDate(input.projectEndDate)
  const startFormula = dateFormula(input.projectStartDate, { year: 2000, month: 1, day: 1 })
  const endFormula = dateFormula(input.projectEndDate, { year: 2100, month: 12, day: 31 })

  const headers = [
    'Work Package Type',
    'Name',
    'Description',
    'Duration Start Date',
    'Duration End Date',
    'Service',
    'Quantity',
    'Work Package ID',
  ]

  const rowsXml: string[] = []
  rowsXml.push(`<row r="1" ht="30" customHeight="1">${headers.map((h, i) => strCell(`${colLetter(i)}1`, h, 1)).join('')}</row>`)

  const existingServiceRows: number[] = []
  existing.forEach((wp, idx) => {
    const r = idx + 2
    const isService = wp.type === 'service'
    if (isService) existingServiceRows.push(r)
    const textStyle = isService ? 6 : 4
    const dateStyle = isService ? 7 : 5
    const qtyNum = isService ? formatQuantityNumber(wp.unitQuantity) : null
    const cells = [
      strCell(`A${r}`, isService ? WP_TYPE_SERVICE : WP_TYPE_RESOURCE, 2),
      strCell(`B${r}`, wp.name, textStyle),
      strCell(`C${r}`, wp.description || '', textStyle),
      dateCell(`D${r}`, wp.startDate, dateStyle),
      dateCell(`E${r}`, wp.endDate, dateStyle),
      strCell(`F${r}`, isService ? wp.serviceName : '', 2),
      isService && qtyNum !== null ? numCell(`G${r}`, qtyNum, 23) : strCell(`G${r}`, isService ? wp.unitQuantity : '', isService ? 23 : 2),
      strCell(`H${r}`, wp.id, 2),
    ].join('')
    rowsXml.push(`<row r="${r}" ht="22" customHeight="1">${cells}</row>`)
  })

  for (let r = newStartRow; r <= totalRows; r += 1) {
    const cells = [
      strCell(`A${r}`, '', 8),
      strCell(`B${r}`, '', 8),
      strCell(`C${r}`, '', 8),
      strCell(`D${r}`, '', 9),
      strCell(`E${r}`, '', 9),
      strCell(`F${r}`, '', 8),
      strCell(`G${r}`, '', 10),
      strCell(`H${r}`, '', 2),
    ].join('')
    rowsXml.push(`<row r="${r}" ht="22" customHeight="1">${cells}</row>`)
  }

  const endDateWarningCf = `<conditionalFormatting sqref="E2:E${totalRows}">
    <cfRule type="expression" dxfId="2" priority="1" stopIfTrue="1"><formula>AND(ISNUMBER(D2),ISNUMBER(E2),E2&lt;D2)</formula></cfRule>
  </conditionalFormatting>`

  const conditionalFormattingXml = newStartRow <= totalRows
    ? `${endDateWarningCf}
  <conditionalFormatting sqref="A${newStartRow}:E${totalRows}">
    <cfRule type="expression" dxfId="1" priority="2" stopIfTrue="1"><formula>$A${newStartRow}="${WP_TYPE_RESOURCE}"</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="F${newStartRow}:G${totalRows}">
    <cfRule type="expression" dxfId="3" priority="3" stopIfTrue="1"><formula>$A${newStartRow}="${WP_TYPE_RESOURCE}"</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="A${newStartRow}:G${totalRows}">
    <cfRule type="expression" dxfId="0" priority="4" stopIfTrue="1"><formula>$A${newStartRow}="${WP_TYPE_SERVICE}"</formula></cfRule>
  </conditionalFormatting>`
    : endDateWarningCf

  const validations: string[] = []
  if (newStartRow <= totalRows) {
    validations.push(`<dataValidation type="list" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Invalid Work Package Type" error="Select Resource Based (Time) or Service Based (Unit) from the dropdown." sqref="A${newStartRow}:A${totalRows}"><formula1>WP_Types</formula1></dataValidation>`)
  }
  validations.push(`<dataValidation type="date" operator="between" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Invalid Start Date" error="Use DD-MMM-YYYY (e.g. 25-Dec-2026) or YYYY-MM-DD. Start Date must be between ${escXml(startDisp)} and ${escXml(endDisp)}." sqref="D2:D${totalRows}"><formula1>${startFormula}</formula1><formula2>IF(ISNUMBER(E2),MIN(E2,${endFormula}),${endFormula})</formula2></dataValidation>`)
  validations.push(`<dataValidation type="date" operator="between" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Invalid End Date" error="Use DD-MMM-YYYY (e.g. 25-Dec-2026) or YYYY-MM-DD. End Date must be on or after Start Date (up to ${escXml(endDisp)})." sqref="E2:E${totalRows}"><formula1>IF(ISNUMBER(D2),MAX(D2,${startFormula}),${startFormula})</formula1><formula2>${endFormula}</formula2></dataValidation>`)
  if (newStartRow <= totalRows && hasServices) {
    validations.push(`<dataValidation type="list" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorStyle="stop" errorTitle="Service Not Allowed / Invalid" error="Service is allowed ONLY for Service Based (Unit) rows. Leave blank for Resource Based (Time)." sqref="F${newStartRow}:F${totalRows}"><formula1>IF($A${newStartRow}="${WP_TYPE_SERVICE}",WP_Services,WP_Empty)</formula1></dataValidation>`)
  }
  if (existingServiceRows.length > 0) {
    const firstExistingSvcRow = existingServiceRows[0]
    const existingQtySqref = existingServiceRows.map(r => `G${r}`).join(' ')
    validations.push(`<dataValidation type="custom" allowBlank="0" showInputMessage="0" showErrorMessage="1" errorStyle="stop" errorTitle="Invalid Quantity" error="Quantity must be a positive number with up to 3 decimal places." sqref="${existingQtySqref}"><formula1>AND(ISNUMBER(G${firstExistingSvcRow}),G${firstExistingSvcRow}&gt;0,ABS(G${firstExistingSvcRow}-ROUND(G${firstExistingSvcRow},3))&lt;0.0000001)</formula1></dataValidation>`)
  }
  if (newStartRow <= totalRows) {
    validations.push(`<dataValidation type="custom" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorStyle="stop" errorTitle="Quantity Not Allowed / Invalid" error="Quantity is allowed ONLY for Service Based (Unit) rows (positive number, max 3 decimal places). Leave blank for Resource Based (Time)." sqref="G${newStartRow}:G${totalRows}"><formula1>AND($A${newStartRow}="${WP_TYPE_SERVICE}",ISNUMBER(G${newStartRow}),G${newStartRow}&gt;0,ABS(G${newStartRow}-ROUND(G${newStartRow},3))&lt;0.0000001)</formula1></dataValidation>`)
  }

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:H${totalRows}"/>
  <sheetViews>
    <sheetView showGridLines="1" tabSelected="1" workbookViewId="0">
      <pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>
      <selection pane="bottomLeft" activeCell="B2" sqref="B2"/>
    </sheetView>
  </sheetViews>
  <sheetFormatPr defaultRowHeight="22"/>
  <cols>
    <col min="1" max="1" width="30" customWidth="1"/>
    <col min="2" max="2" width="30" customWidth="1"/>
    <col min="3" max="3" width="42" customWidth="1"/>
    <col min="4" max="5" width="22" customWidth="1"/>
    <col min="6" max="6" width="28" customWidth="1"/>
    <col min="7" max="7" width="16" customWidth="1"/>
    <col min="8" max="8" width="22" customWidth="1"/>
  </cols>
  <sheetData>${rowsXml.join('')}</sheetData>
  <sheetProtection sheet="1" objects="1" scenarios="1" formatColumns="0" formatRows="0" sort="0" autoFilter="0"/>
  <autoFilter ref="A1:H${totalRows}"/>
  ${conditionalFormattingXml}
  ${validations.length ? `<dataValidations count="${validations.length}">${validations.join('')}</dataValidations>` : ''}
</worksheet>`
}

function buildResultUploadDataSheetXml(
  input: WorkPackageTemplateInput,
  rows: WorkPackageResultExportRow[],
  serviceCount: number,
): string {
  const totalRows = Math.max(rows.length + 1, 2)
  const hasServices = serviceCount > 0
  const startDisp = formatDisplayDate(input.projectStartDate)
  const endDisp = formatDisplayDate(input.projectEndDate)
  const startFormula = dateFormula(input.projectStartDate, { year: 2000, month: 1, day: 1 })
  const endFormula = dateFormula(input.projectEndDate, { year: 2100, month: 12, day: 31 })

  const headers = [
    'Work Package Type',
    'Name',
    'Description',
    'Duration Start Date',
    'Duration End Date',
    'Service',
    'Quantity',
    'Work Package ID',
    'Status',
    'Reason',
  ]

  const rowsXml: string[] = []
  rowsXml.push(`<row r="1" ht="28" customHeight="1">${headers.map((h, i) => strCell(`${colLetter(i)}1`, h, 1)).join('')}</row>`)

  const editableNewRows: number[] = []
  const editableServiceDropdownRows: number[] = []
  const editableQtyRows: number[] = []

  rows.forEach((row, idx) => {
    const r = idx + 2
    const isService = row.type === 'service'
    const isResource = row.type === 'resource'
    const typeCellLabel = isService ? WP_TYPE_SERVICE : isResource ? WP_TYPE_RESOURCE : (row.rawType || '')
    const normStatus = (row.status || '').trim().toLowerCase()
    const isCompletedRow = normStatus === 'success' || normStatus === 'updated' || normStatus === 'unchanged'
    const isExisting = Boolean(row.isExisting || (row.workPackageId && normStatus !== 'failed'))
    if (!isExisting && !isCompletedRow) {
      editableNewRows.push(r)
      editableServiceDropdownRows.push(r)
    }
    if (!isCompletedRow && (isService || !isExisting)) {
      editableQtyRows.push(r)
    }
    const textStyle = isCompletedRow ? 2 : (isService ? 6 : isResource ? 4 : 8)
    const dateStyle = isCompletedRow ? 22 : (isService ? 7 : isResource ? 5 : 9)
    const qtyNum = (!isResource || !isCompletedRow) ? formatQuantityNumber(row.unitQuantity) : null
    const statusStyle = isCompletedRow
      ? 18
      : normStatus === 'failed'
        ? 19
        : 20
    const qtyCellStyle = isCompletedRow
      ? (qtyNum !== null ? 3 : 2)
      : isService
        ? 23
        : isExisting
          ? 2
          : 10
    const serviceCellStyle = (isExisting || isCompletedRow) ? 2 : textStyle
    const exportServiceVal = isResource && isCompletedRow ? '' : row.service
    const exportQtyVal = isResource && isCompletedRow ? '' : row.unitQuantity

    const cells = [
      strCell(`A${r}`, typeCellLabel, (isExisting || isCompletedRow) ? 2 : textStyle),
      strCell(`B${r}`, row.name, textStyle),
      strCell(`C${r}`, row.description || '', textStyle),
      dateCell(`D${r}`, row.startDate, dateStyle),
      dateCell(`E${r}`, row.endDate, dateStyle),
      strCell(`F${r}`, exportServiceVal, serviceCellStyle),
      exportQtyVal && qtyNum !== null
        ? numCell(`G${r}`, qtyNum, qtyCellStyle)
        : strCell(`G${r}`, exportQtyVal, qtyCellStyle),
      strCell(`H${r}`, row.workPackageId || '', 2),
      strCell(`I${r}`, row.status || '', statusStyle),
      strCell(`J${r}`, row.reason || '', 21),
    ].join('')
    rowsXml.push(`<row r="${r}" ht="22" customHeight="1">${cells}</row>`)
  })

  const validations: string[] = []
  if (editableNewRows.length > 0) {
    validations.push(`<dataValidation type="list" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Invalid Work Package Type" error="Select Resource Based (Time) or Service Based (Unit) from the dropdown." sqref="${editableNewRows.map(r => `A${r}`).join(' ')}"><formula1>WP_Types</formula1></dataValidation>`)
  }
  validations.push(
    `<dataValidation type="date" operator="between" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Invalid Start Date" error="Use DD-MMM-YYYY (e.g. 25-Dec-2026) or YYYY-MM-DD. Start Date must be between ${escXml(startDisp)} and ${escXml(endDisp)}." sqref="D2:D${totalRows}"><formula1>${startFormula}</formula1><formula2>IF(ISNUMBER(E2),MIN(E2,${endFormula}),${endFormula})</formula2></dataValidation>`,
    `<dataValidation type="date" operator="between" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Invalid End Date" error="Use DD-MMM-YYYY (e.g. 25-Dec-2026) or YYYY-MM-DD. End Date must be on or after Start Date (up to ${escXml(endDisp)})." sqref="E2:E${totalRows}"><formula1>IF(ISNUMBER(D2),MAX(D2,${startFormula}),${startFormula})</formula1><formula2>${endFormula}</formula2></dataValidation>`,
  )
  if (hasServices && editableServiceDropdownRows.length > 0) {
    const firstSvcRow = editableServiceDropdownRows[0]
    validations.push(`<dataValidation type="list" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorStyle="stop" errorTitle="Service Not Allowed / Invalid" error="Service is allowed ONLY for Service Based (Unit) rows. Leave blank for Resource Based (Time)." sqref="${editableServiceDropdownRows.map(r => `F${r}`).join(' ')}"><formula1>IF($A${firstSvcRow}="${WP_TYPE_SERVICE}",WP_Services,WP_Empty)</formula1></dataValidation>`)
  }
  if (editableQtyRows.length > 0) {
    const firstQtyRow = editableQtyRows[0]
    validations.push(`<dataValidation type="custom" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorStyle="stop" errorTitle="Quantity Not Allowed / Invalid" error="Quantity is allowed ONLY for Service Based (Unit) rows (positive number, max 3 decimal places). Leave blank for Resource Based (Time)." sqref="${editableQtyRows.map(r => `G${r}`).join(' ')}"><formula1>AND($A${firstQtyRow}="${WP_TYPE_SERVICE}",ISNUMBER(G${firstQtyRow}),G${firstQtyRow}&gt;0,ABS(G${firstQtyRow}-ROUND(G${firstQtyRow},3))&lt;0.0000001)</formula1></dataValidation>`)
  }

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:J${totalRows}"/>
  <sheetViews>
    <sheetView showGridLines="1" tabSelected="1" workbookViewId="0">
      <pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>
      <selection pane="bottomLeft" activeCell="A2" sqref="A2"/>
    </sheetView>
  </sheetViews>
  <sheetFormatPr defaultRowHeight="22"/>
  <cols>
    <col min="1" max="1" width="30" customWidth="1"/>
    <col min="2" max="2" width="30" customWidth="1"/>
    <col min="3" max="3" width="42" customWidth="1"/>
    <col min="4" max="5" width="22" customWidth="1"/>
    <col min="6" max="6" width="28" customWidth="1"/>
    <col min="7" max="7" width="16" customWidth="1"/>
    <col min="8" max="8" width="22" customWidth="1"/>
    <col min="9" max="9" width="16" customWidth="1"/>
    <col min="10" max="10" width="50" customWidth="1"/>
  </cols>
  <sheetData>${rowsXml.join('')}</sheetData>
  <sheetProtection sheet="1" objects="1" scenarios="1" formatColumns="0" formatRows="0" sort="0" autoFilter="0"/>
  <autoFilter ref="A1:J${totalRows}"/>
  <conditionalFormatting sqref="E2:E${totalRows}">
    <cfRule type="expression" dxfId="2" priority="1" stopIfTrue="1"><formula>AND(ISNUMBER(D2),ISNUMBER(E2),E2&lt;D2)</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="A2:E${totalRows}">
    <cfRule type="expression" dxfId="1" priority="2" stopIfTrue="1"><formula>AND($H2="",$I2&lt;&gt;"Success",$I2&lt;&gt;"Updated",$I2&lt;&gt;"Unchanged",$A2="${WP_TYPE_RESOURCE}")</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="F2:G${totalRows}">
    <cfRule type="expression" dxfId="3" priority="3" stopIfTrue="1"><formula>AND($H2="",$I2&lt;&gt;"Success",$I2&lt;&gt;"Updated",$I2&lt;&gt;"Unchanged",$A2="${WP_TYPE_RESOURCE}")</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="A2:G${totalRows}">
    <cfRule type="expression" dxfId="0" priority="4" stopIfTrue="1"><formula>AND($H2="",$I2&lt;&gt;"Success",$I2&lt;&gt;"Updated",$I2&lt;&gt;"Unchanged",$A2="${WP_TYPE_SERVICE}")</formula></cfRule>
  </conditionalFormatting>
  ${validations.length ? `<dataValidations count="${validations.length}">${validations.join('')}</dataValidations>` : ''}
</worksheet>`
}

function packageWorkbook(params: {
  legendXml: string
  uploadXml: string
  sampleXml: string
  dropdownXml: string
  serviceCount: number
  projectDateCount: number
}): Uint8Array {
  const definedNames: string[] = [
    `<definedName name="WP_Types">'Dropdown Values'!$A$2:$A$3</definedName>`,
    `<definedName name="WP_Empty">'Dropdown Values'!$D$2:$D$2</definedName>`,
  ]
  if (params.serviceCount > 0) {
    definedNames.push(`<definedName name="WP_Services">'Dropdown Values'!$B$2:$B$${params.serviceCount + 1}</definedName>`)
  }
  if (params.projectDateCount > 0) {
    definedNames.push(`<definedName name="WP_ProjectDates">'Dropdown Values'!$C$2:$C$${params.projectDateCount + 1}</definedName>`)
  }

  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet4.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`

  const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`

  const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <bookViews><workbookView activeTab="1"/></bookViews>
  <sheets>
    <sheet name="Legend" sheetId="1" r:id="rId1"/>
    <sheet name="Upload Data" sheetId="2" r:id="rId2"/>
    <sheet name="Sample Data" sheetId="3" r:id="rId3"/>
    <sheet name="Dropdown Values" sheetId="4" state="hidden" r:id="rId4"/>
  </sheets>
  <definedNames>${definedNames.join('')}</definedNames>
  <calcPr calcId="191029" forceFullCalc="1"/>
</workbook>`

  const workbookRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet4.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`

  const files: Record<string, Uint8Array> = {
    '[Content_Types].xml': enc.encode(contentTypes),
    '_rels/.rels': enc.encode(rootRels),
    'xl/workbook.xml': enc.encode(workbookXml),
    'xl/_rels/workbook.xml.rels': enc.encode(workbookRels),
    'xl/styles.xml': enc.encode(buildStylesXml()),
    'xl/worksheets/sheet1.xml': enc.encode(params.legendXml),
    'xl/worksheets/sheet2.xml': enc.encode(params.uploadXml),
    'xl/worksheets/sheet3.xml': enc.encode(params.sampleXml),
    'xl/worksheets/sheet4.xml': enc.encode(params.dropdownXml),
  }

  return zipSync(files, { level: 6 })
}

function collectServiceNames(serviceOptions: Array<{ code: string; name: string }>): string[] {
  const seen = new Set<string>()
  const names: string[] = []
  for (const option of serviceOptions) {
    const label = (option.name || option.code || '').trim()
    if (!label) continue
    const key = label.toLowerCase()
    if (seen.has(key)) continue
    seen.add(key)
    names.push(label)
  }
  return names
}

/** Builds a live project-specific Work Package Bulk Upload Excel template (.xlsx). */
export function buildWorkPackageTemplateWorkbook(input: WorkPackageTemplateInput): Uint8Array {
  const serviceNames = collectServiceNames(input.serviceOptions)
  return packageWorkbook({
    legendXml: buildLegendSheetXml(input),
    uploadXml: buildUploadDataSheetXml(input, serviceNames.length),
    sampleXml: buildSampleDataSheetXml(input),
    dropdownXml: buildDropdownValuesSheetXml(serviceNames, []),
    serviceCount: serviceNames.length,
    projectDateCount: 0,
  })
}

/** Builds a Work Package Bulk Upload Result Excel (.xlsx) preserving all 8 columns + Status & Reason. */
export function buildWorkPackageResultWorkbook(
  input: WorkPackageTemplateInput,
  rows: WorkPackageResultExportRow[],
): Uint8Array {
  const serviceNames = collectServiceNames(input.serviceOptions)
  return packageWorkbook({
    legendXml: buildLegendSheetXml(input),
    uploadXml: buildResultUploadDataSheetXml(input, rows, serviceNames.length),
    sampleXml: buildSampleDataSheetXml(input),
    dropdownXml: buildDropdownValuesSheetXml(serviceNames, []),
    serviceCount: serviceNames.length,
    projectDateCount: 0,
  })
}
