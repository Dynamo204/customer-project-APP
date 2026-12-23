import { zipSync } from 'fflate'

export type BillingTemplateWorkPackage = {
  id: string
  name: string
  type?: string
  assignedToItem?: string
  plannedRevenue?: number | null
}

export type BillingTemplateExistingRow = {
  sapItemNumber: string
  contractType: string
  workPackageLabel: string
  plannedRevenue?: number | string | null
  status?: string
}

export type BillingTemplateInput = {
  projectId: string
  projectCurrency?: string
  workPackages: BillingTemplateWorkPackage[]
  existingRows?: BillingTemplateExistingRow[]
  existingItemStatuses?: Array<{ sapItemNumber: string; status: string }>
  nextItemNumber?: number
}

export type BillingResultExportRow = {
  excelItemNumber: string
  sapItemNumber: string
  contractType: string
  workPackageLabel: string
  plannedRevenue?: string
  amountToBill?: string
  itemStatus?: string
  status?: string
  reason?: string
}

export const BILLING_CONTRACT_TYPE_OPTIONS = [
  'T&M',
  'Fixed',
  'Periodic Service',
  'Usage based',
] as const

const encoder = new TextEncoder()
const MAX_INPUT_ROWS = 500
const VALIDATION_LAST_ROW = 1000
const NO_UNASSIGNED_RESOURCE_WP = '(No unassigned Resource work packages)'
const NO_UNASSIGNED_SERVICE_WP = '(No unassigned Service work packages)'
const NO_UNASSIGNED_ANY_WP = '(No unassigned work packages)'

function escapeXml(value: string) {
  return value
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&apos;')
}

function columnLetter(indexZeroBased: number) {
  let value = indexZeroBased + 1
  let name = ''
  while (value > 0) {
    const remainder = (value - 1) % 26
    name = String.fromCharCode(65 + remainder) + name
    value = Math.floor((value - 1) / 26)
  }
  return name
}

function inlineCell(address: string, value: string, style?: number) {
  const styleAttr = style != null ? ` s="${style}"` : ''
  if (!value) return `<c r="${address}"${styleAttr}/>`
  return `<c r="${address}"${styleAttr} t="inlineStr"><is><t xml:space="preserve">${escapeXml(value)}</t></is></c>`
}

function numberCell(address: string, value: number, style?: number) {
  const styleAttr = style != null ? ` s="${style}"` : ''
  return `<c r="${address}"${styleAttr}><v>${value}</v></c>`
}

function numericOrInlineCell(address: string, raw: string, style?: number) {
  const text = (raw || '').replace(/,/g, '').trim()
  if (!text) return `<c r="${address}"${style != null ? ` s="${style}"` : ''}/>`
  const parsed = Number(text)
  if (Number.isFinite(parsed) && text !== '') return numberCell(address, parsed, style)
  return inlineCell(address, raw, style)
}

export function isServiceWorkPackageType(type?: string, name?: string) {
  const normalized = String(type || '').trim().toLowerCase()
  return normalized === 'u' || normalized === 'service' || (!normalized && /^service$/i.test(String(name || '').trim()))
}

export function formatBillingWorkPackageLabel(wp: { id: string; name?: string }) {
  const id = String(wp.id || '').trim()
  const name = String(wp.name || '').trim()
  if (id && name) return `${id} - ${name}`
  return id || name
}

const UPLOAD_HEADERS: Array<{ label: string; width: number }> = [
  { label: 'Billing Item', width: 18 },
  { label: 'Contract Type', width: 24 },
  { label: 'Assigned Work Packages', width: 46 },
  { label: 'Planned Revenue (Auto)', width: 26 },
  { label: 'Status / Rejection Reason', width: 26 },
]

const RESULT_EXTRA_HEADERS: Array<{ label: string; width: number }> = [
  { label: 'SAP Item #', width: 16 },
  { label: 'Status', width: 16 },
  { label: 'Reason', width: 54 },
]

function billingItemStatusStyleIndex(status?: string) {
  const lower = String(status || '').trim().toLowerCase()
  if (!lower || lower === 'new') return 22
  if (lower.includes('complete')) return 16
  if (lower.includes('progress')) return 24
  if (lower === 'open') return 18
  return 17
}

function buildStylesXml() {
  // Style indices:
  // 0: default
  // 1: dark navy header (white bold, wrapped, centered, LOCKED)
  // 2: normal input cell (thin border, UNLOCKED)
  // 3: amount cell (#,##0.00, thin border, right aligned, UNLOCKED)
  // 4: title banner (navy fill, 13pt bold white)
  // 5: subtitle note (soft blue-gray fill, italic)
  // 6: legend header (slate fill, white bold)
  // 7: legend body (wrapped, thin border)
  // 8: T&M sample row fill (soft blue #DCEEFF)
  // 9: Fixed sample row fill (soft green #DCFCE7)
  // 10: Periodic sample row fill (soft amber #FEF3C7)
  // 11: Usage sample row fill (soft lavender #EDE9FE)
  // 12: T&M amount (#,##0.00 + soft blue)
  // 13: Fixed amount (#,##0.00 + soft green)
  // 14: Periodic amount (#,##0.00 + soft amber)
  // 15: Usage amount (#,##0.00 + soft lavender)
  // 16: Status Success / Completed (soft green bold, LOCKED)
  // 17: Status Failed / Rejection Reason (soft red bold, LOCKED)
  // 18: Status Unknown / Open (soft amber bold, LOCKED)
  // 19: Planned Revenue auto cell (#,##0.00, light white #F7F7F7, right aligned, LOCKED)
  // 20: Success locked text cell (soft green #DCFCE7, dark green text, LOCKED)
  // 21: Success locked amount cell (#,##0.00, soft green #DCFCE7, dark green text, right aligned, LOCKED)
  // 22: Locked read-only result metadata cell (light white #F7F7F7, LOCKED)
  // 23: Preloaded locked text cell (light white #F7F7F7, italic slate, LOCKED)
  // 24: Status In Progress (soft blue #EEF5FC, bold #0A6ED1, LOCKED)
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1">
    <numFmt numFmtId="164" formatCode="#,##0.00"/>
  </numFmts>
  <fonts count="8">
    <font><sz val="10"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="13"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><i/><sz val="10"/><color rgb="FF334155"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF166534"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF991B1B"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF92400E"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF0A6ED1"/><name val="Calibri"/></font>
  </fonts>
  <fills count="12">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1E3A5F"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF7F7F7"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF334155"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEEF5FC"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEDF7F2"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFDF8E7"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF1EDF8"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF7F7F7"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FFCBD5E1"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="25">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="10" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="0"/></xf>
    <xf numFmtId="164" fontId="0" fillId="10" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="0"/></xf>
    <xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="1" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="10" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="164" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="6" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="8" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="4" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="5" fillId="9" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="6" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="164" fontId="3" fillId="11" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="4" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <xf numFmtId="164" fontId="4" fillId="6" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="11" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="3" fillId="11" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="7" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="1"/></xf>
  </cellXfs>
  <dxfs count="9">
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFEEF5FC"/><bgColor rgb="FFEEF5FC"/></patternFill></fill></dxf>
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFEDF7F2"/><bgColor rgb="FFEDF7F2"/></patternFill></fill></dxf>
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFDF8E7"/><bgColor rgb="FFFDF8E7"/></patternFill></fill></dxf>
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFF1EDF8"/><bgColor rgb="FFF1EDF8"/></patternFill></fill></dxf>
    <dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>
    <dxf><font><b/><color rgb="FF9C6500"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFFFEB9C"/><bgColor rgb="FFFFEB9C"/></patternFill></fill></dxf>
    <dxf><font><b/><color rgb="FF0A6ED1"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFEEF5FC"/><bgColor rgb="FFEEF5FC"/></patternFill></fill></dxf>
    <dxf><font><b/><color rgb="FF166534"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFEDF7F2"/><bgColor rgb="FFEDF7F2"/></patternFill></fill></dxf>
    <dxf><font><b/><color rgb="FF92400E"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFFDF8E7"/><bgColor rgb="FFFDF8E7"/></patternFill></fill></dxf>
  </dxfs>
</styleSheet>`
}

function buildUploadDataSheetXml(
  workPackageCount: number,
  existingStatusCount: number,
  resultRows?: BillingResultExportRow[],
  existingRows?: BillingTemplateExistingRow[],
) {
  const includeResults = Array.isArray(resultRows)
  const headers = includeResults ? [...UPLOAD_HEADERS, ...RESULT_EXTRA_HEADERS] : UPLOAD_HEADERS
  const lastColLetter = columnLetter(headers.length - 1)

  const colTags = headers
    .map((header, index) => `<col min="${index + 1}" max="${index + 1}" width="${header.width}" customWidth="1"/>`)
    .join('')

  const headerCells = headers
    .map((header, index) => inlineCell(`${columnLetter(index)}1`, header.label, 1))
    .join('')

  const preloadedRows = includeResults ? [] : (existingRows || []).filter(r => r.sapItemNumber || r.workPackageLabel)
  const newStartRow = preloadedRows.length + 2
  const cfStart = includeResults ? 2 : newStartRow

  const wpRefLastRow = Math.max(2, workPackageCount + 1)
  const statusRefLastRow = Math.max(2, existingStatusCount + 1)
  const totalRows = includeResults
    ? Math.max(resultRows.length + 1, 2)
    : Math.max(MAX_INPUT_ROWS + 1, newStartRow + 100)
  const validationEndRow = Math.max(VALIDATION_LAST_ROW, totalRows)

  const plannedRevFormula = (r: number) =>
    `IF(TRIM($C${r})="","",IFERROR(INDEX('Project Work Packages'!$G$2:$G$${wpRefLastRow},MATCH(TRIM($C${r}),'Project Work Packages'!$F$2:$F$${wpRefLastRow},0)),""))`

  const itemStatusFormula = (r: number) => existingStatusCount > 0
    ? `IF(TRIM($A${r})="","",IFERROR(INDEX('Dropdown Values'!$F$2:$F$${statusRefLastRow},MATCH(TRIM($A${r}),'Dropdown Values'!$E$2:$E$${statusRefLastRow},0)),"New"))`
    : `IF(TRIM($A${r})="","","New")`

  const rowsXml: string[] = [`<row r="1" ht="34" customHeight="1">${headerCells}</row>`]

  if (includeResults) {
    resultRows.forEach((row, idx) => {
      const r = idx + 2
      const statusLower = String(row.status || '').trim().toLowerCase()
      const isSuccess = statusLower === 'success'
      const statusStyle = isSuccess ? 16 : statusLower === 'failed' ? 17 : statusLower ? 18 : 22
      const textStyle = isSuccess ? 20 : 2
      const metaStyle = isSuccess ? 20 : 22

      const rawPlanned = (row.plannedRevenue || row.amountToBill || '').replace(/,/g, '').trim()
      const parsedPlannedRev = Number(rawPlanned)
      const plannedRevCell = isSuccess
        ? numericOrInlineCell(`D${r}`, rawPlanned, 21)
        : workPackageCount > 0
          ? `<c r="D${r}" s="19"><f>${plannedRevFormula(r)}</f>${Number.isFinite(parsedPlannedRev) && rawPlanned !== '' ? `<v>${parsedPlannedRev}</v>` : ''}</c>`
          : numericOrInlineCell(`D${r}`, rawPlanned, 19)

      const liveItemStatusText = String(row.itemStatus || '').trim()
      const itemStatusCell = liveItemStatusText
        ? inlineCell(`E${r}`, liveItemStatusText, billingItemStatusStyleIndex(liveItemStatusText))
        : `<c r="E${r}" s="22" t="str"><f>${escapeXml(itemStatusFormula(r))}</f><v>${isSuccess ? 'Open' : ''}</v></c>`

      rowsXml.push(
        `<row r="${r}" ht="22" customHeight="1">${[
          numericOrInlineCell(`A${r}`, row.excelItemNumber, textStyle),
          inlineCell(`B${r}`, row.contractType, textStyle),
          inlineCell(`C${r}`, row.workPackageLabel, textStyle),
          plannedRevCell,
          itemStatusCell,
          numericOrInlineCell(`F${r}`, row.sapItemNumber, metaStyle),
          inlineCell(`G${r}`, row.status || '', statusStyle),
          inlineCell(`H${r}`, row.reason || '', metaStyle),
        ].join('')}</row>`,
      )
    })
  } else {
    // 1. Pre-load existing SAP Billing Items as locked (#F7F7F7) read-only rows at the top
    preloadedRows.forEach((row, idx) => {
      const r = idx + 2
      const hasKnownRev = typeof row.plannedRevenue === 'number' && Number.isFinite(row.plannedRevenue)
      const plannedRevCell = workPackageCount > 0
        ? `<c r="D${r}" s="19"><f>${plannedRevFormula(r)}</f>${hasKnownRev ? `<v>${row.plannedRevenue}</v>` : ''}</c>`
        : hasKnownRev
          ? `<c r="D${r}" s="19"><v>${row.plannedRevenue}</v></c>`
          : `<c r="D${r}" s="19"/>`
      const liveStatus = String(row.status || 'Open').trim() || 'Open'
      rowsXml.push(
        `<row r="${r}" ht="22" customHeight="1">${[
          numericOrInlineCell(`A${r}`, row.sapItemNumber, 23),
          inlineCell(`B${r}`, row.contractType, 23),
          inlineCell(`C${r}`, row.workPackageLabel, 23),
          plannedRevCell,
          inlineCell(`E${r}`, liveStatus, billingItemStatusStyleIndex(liveStatus)),
        ].join('')}</row>`,
      )
    })

    // 2. Editable blank rows below existing SAP Billing Items
    for (let rowIndex = newStartRow; rowIndex <= totalRows; rowIndex += 1) {
      // Col D: Locked live Planned Revenue for ALL 4 contract types
      const plannedRevenueCell = workPackageCount > 0
        ? `<c r="D${rowIndex}" s="19"><f>${plannedRevFormula(rowIndex)}</f></c>`
        : `<c r="D${rowIndex}" s="19"/>`
      // Col E: Locked live Status / Rejection Reason looked up by Billing Item #
      const itemStatusCell = `<c r="E${rowIndex}" s="22"><f>${escapeXml(itemStatusFormula(rowIndex))}</f></c>`
      rowsXml.push(
        `<row r="${rowIndex}" ht="22" customHeight="1">${[
          `<c r="A${rowIndex}" s="2"/>`,
          `<c r="B${rowIndex}" s="2"/>`,
          `<c r="C${rowIndex}" s="2"/>`,
          plannedRevenueCell,
          itemStatusCell,
        ].join('')}</row>`,
      )
    }
  }

  const wrapResultGuard = (formula: string) => (includeResults ? `AND($G${cfStart}&lt;&gt;"Success",${formula})` : formula)

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  <dimension ref="A1:${lastColLetter}${totalRows}"/>
  <sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A${cfStart}" sqref="A${cfStart}"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="22"/>
  <cols>${colTags}</cols>
  <sheetData>${rowsXml.join('')}</sheetData>
  <sheetProtection sheet="1" objects="1" scenarios="1" formatColumns="0" formatRows="0" sort="0" autoFilter="0"/>
  <autoFilter ref="A1:${lastColLetter}${totalRows}"/>
  <conditionalFormatting sqref="C${cfStart}:C${validationEndRow}">
    <cfRule type="expression" dxfId="4" priority="1" stopIfTrue="1"><formula>${wrapResultGuard(`AND(TRIM($C${cfStart})&lt;&gt;"",OR(COUNTIF($C$2:$C$${validationEndRow},$C${cfStart})&gt;1,LEFT(TRIM($C${cfStart}),1)="(",IF(TRIM($B${cfStart})="usage based",COUNTIF(WP_Service,$C${cfStart})=0,IF(TRIM($B${cfStart})="",COUNTIF(WP_All,$C${cfStart})=0,AND(COUNTIF(ContractTypes,$B${cfStart})&gt;0,COUNTIF(WP_Resource,$C${cfStart})=0)))))`)}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="B${cfStart}:B${validationEndRow}">
    <cfRule type="expression" dxfId="4" priority="2" stopIfTrue="1"><formula>${wrapResultGuard(`AND(TRIM($B${cfStart})&lt;&gt;"",OR(COUNTIF(ContractTypes,$B${cfStart})=0,AND($A${cfStart}&lt;&gt;"",COUNTIFS($A$2:$A$${validationEndRow},$A${cfStart},$B$2:$B$${validationEndRow},"&lt;&gt;"&amp;$B${cfStart},$B$2:$B$${validationEndRow},"&lt;&gt;")&gt;0)))`)}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="D${cfStart}:D${validationEndRow}">
    <cfRule type="expression" dxfId="5" priority="3" stopIfTrue="1"><formula>${wrapResultGuard(`AND(OR($A${cfStart}&lt;&gt;"",TRIM($C${cfStart})&lt;&gt;""),IF($A${cfStart}="",N($D${cfStart})&lt;=0,SUMIFS($D$2:$D$${validationEndRow},$A$2:$A$${validationEndRow},$A${cfStart})&lt;=0))`)}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="E${cfStart}:E${validationEndRow}">
    <cfRule type="expression" dxfId="7" priority="4" stopIfTrue="1"><formula>ISNUMBER(SEARCH("complete",LOWER($E${cfStart})))</formula></cfRule>
    <cfRule type="expression" dxfId="6" priority="5" stopIfTrue="1"><formula>ISNUMBER(SEARCH("progress",LOWER($E${cfStart})))</formula></cfRule>
    <cfRule type="expression" dxfId="8" priority="6" stopIfTrue="1"><formula>TRIM(LOWER($E${cfStart}))="open"</formula></cfRule>
    <cfRule type="expression" dxfId="4" priority="7" stopIfTrue="1"><formula>AND(TRIM($E${cfStart})&lt;&gt;"",TRIM(LOWER($E${cfStart}))&lt;&gt;"new")</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="A${cfStart}:C${validationEndRow}">
    <cfRule type="expression" dxfId="0" priority="8"><formula>${wrapResultGuard(`TRIM(LOWER($B${cfStart}))="t&amp;m"`)}</formula></cfRule>
    <cfRule type="expression" dxfId="1" priority="9"><formula>${wrapResultGuard(`TRIM(LOWER($B${cfStart}))="fixed"`)}</formula></cfRule>
    <cfRule type="expression" dxfId="2" priority="10"><formula>${wrapResultGuard(`TRIM(LOWER($B${cfStart}))="periodic service"`)}</formula></cfRule>
    <cfRule type="expression" dxfId="3" priority="11"><formula>${wrapResultGuard(`TRIM(LOWER($B${cfStart}))="usage based"`)}</formula></cfRule>
  </conditionalFormatting>
  <dataValidations count="3">
    <dataValidation type="whole" operator="greaterThanOrEqual" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Invalid Billing Item" error="Billing Item must be a whole number (1 or greater)." sqref="A${cfStart}:A${validationEndRow}">
      <formula1>1</formula1>
    </dataValidation>
    <dataValidation type="list" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Invalid Contract Type" error="Please select T&amp;M, Fixed, Periodic Service, or Usage based from the dropdown." sqref="B${cfStart}:B${validationEndRow}">
      <formula1>ContractTypes</formula1>
    </dataValidation>
    <dataValidation type="list" errorStyle="warning" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Check Work Package" error="Select an available Work Package from the dropdown. Each WP can only be assigned once." sqref="C${cfStart}:C${validationEndRow}">
      <formula1>IF($B${cfStart}="Usage based",WP_Service,IF($B${cfStart}="",WP_All,WP_Resource))</formula1>
    </dataValidation>
  </dataValidations>
  <pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
  <pageSetup orientation="landscape"/>
</worksheet>`
}

function buildLegendSheetXml(projectId: string, projectCurrency: string) {
  const colAWidth = 28
  const colBWidth = 38
  const colCWidth = 96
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
  const makeRow = (r: number, a: string, b: string, c: string, sA: number, sB: number, sC: number, minHeight = 26) => {
    const ht = legendRowHeight([[a, colAWidth], [b, colBWidth], [c, colCWidth]], minHeight)
    return `<row r="${r}" ht="${ht}" customHeight="1">${inlineCell(`A${r}`, a, sA)}${inlineCell(`B${r}`, b, sB)}${inlineCell(`C${r}`, c, sC)}</row>`
  }
  const subtitle = `Project Currency: ${projectCurrency || 'INR'}. Project Stage must be P002 (Contract Preparation) or P003 (In Execution) before uploading to SAP.`
  const rowsXml = [
    `<row r="1" ht="30" customHeight="1">${inlineCell('A1', `CUSTOMER PROJECTS – BILLING ITEMS UPLOAD TEMPLATE (${projectId})`, 4)}<c r="B1" s="4"/><c r="C1" s="4"/></row>`,
    `<row r="2" ht="${legendRowHeight([[subtitle, colAWidth + colBWidth + colCWidth]], 26)}" customHeight="1">${inlineCell('A2', subtitle, 5)}<c r="B2" s="5"/><c r="C2" s="5"/></row>`,
    `<row r="3" ht="12" customHeight="1"/>`,
    `<row r="4" ht="26" customHeight="1">${inlineCell('A4', 'Field', 6)}${inlineCell('B4', 'Allowed Values / Format', 6)}${inlineCell('C4', 'Rules & SAP Behavior', 6)}</row>`,
    makeRow(5, 'Billing Item', 'Whole number (1, 2, 3...)', 'Existing SAP Billing Items are pre-loaded as locked rows at the top of Upload Data (skipped automatically on upload). Enter new rows below them: reuse an existing Billing Item number (with the same Contract Type) to add Work Packages to that existing SAP Billing Item, or use a new number (repeated across rows) to create a new Billing Item.', 7, 7, 7),
    makeRow(6, 'Contract Type', 'T&M; Fixed; Periodic Service; Usage based', 'Select from dropdown in column B. All rows with the same Billing Item number must have the exact same Contract Type.', 7, 7, 7),
    makeRow(7, 'Assigned Work Packages', 'WP ID - WP Name (Live dropdown)', 'Each Work Package can belong to only ONE Billing Item. Usage based requires Service-Based WPs; T&M, Fixed, and Periodic Service require Resource-Based WPs. See "Project Work Packages" tab for availability.', 7, 7, 7),
    makeRow(8, 'Planned Revenue (Auto)', 'Auto-calculated & Locked for ALL 4 contract types', 'Read-only locked live SAP Planned Revenue pulled from "Project Work Packages" on every row as soon as a Work Package is selected, and automatically used as the Billing Item amount (> 0 required).', 7, 7, 7),
    makeRow(9, 'Status / Rejection Reason', 'Live SAP Status (Locked / Auto)', 'Shows live SAP status (Open, In Progress, Completed, or Rejection Reason) for existing Billing Items and "New" for brand-new items. Read-only locked column.', 7, 7, 7),
    `<row r="10" ht="14" customHeight="1"/>`,
    `<row r="11" ht="26" customHeight="1">${inlineCell('A11', 'Contract Type Color Guide', 6)}${inlineCell('B11', 'SAP Item Category / Material', 6)}${inlineCell('C11', 'Required Work Package Type & Revenue Rule', 6)}</row>`,
    makeRow(12, 'T&M', 'PS02 / P002 (Time & Expenses)', 'Resource-Based WP • Live Planned Revenue auto-fills in Col D (must be > 0)', 8, 8, 8),
    makeRow(13, 'Fixed', 'PS01 / P001 (Fixed Price)', 'Resource-Based WP • Live Planned Revenue auto-fills in Col D (must be > 0)', 9, 9, 9),
    makeRow(14, 'Periodic Service', 'PS06 / P003 (Periodic Service)', 'Resource-Based WP • Live Planned Revenue auto-fills in Col D (must be > 0)', 10, 10, 10),
    makeRow(15, 'Usage based', 'PS07 / P002 (Usage-Based)', 'Service-Based WP only • Live Planned Revenue auto-fills in Col D (must be > 0)', 11, 11, 11),
    `<row r="16" ht="14" customHeight="1"/>`,
    `<row r="17" ht="26" customHeight="1">${inlineCell('A17', 'Live Excel Warning Color', 6)}${inlineCell('B17', 'Column Triggered', 6)}${inlineCell('C17', 'Meaning & How to Fix Before Upload', 6)}</row>`,
    makeRow(18, 'RED Highlight (Error)', 'Assigned Work Packages (Col C)', 'Duplicate WP used on 2+ rows, WP already assigned in SAP, or WP type does not match Contract Type. SAP allows each WP in only ONE Billing Item.', 17, 7, 7),
    makeRow(19, 'RED Highlight (Error)', 'Contract Type (Col B)', 'Rows sharing the same Billing Item number have different Contract Types, or an invalid Contract Type was entered.', 17, 7, 7),
    makeRow(20, 'AMBER Highlight (Warning)', 'Planned Revenue (Auto) (Col D)', 'Billing Item total Planned Revenue is 0. Maintain billable demands or service revenue on the Work Package first (SAP rejects 0.00).', 18, 7, 7),
    makeRow(21, 'GREEN Locked Row', 'Results Excel Re-upload', 'Rows with Status = Success are locked and skipped automatically on re-upload. Edit only Failed rows and re-upload the same file.', 16, 7, 7),
  ]

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  <dimension ref="A1:C21"/>
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="22"/>
  <cols>
    <col min="1" max="1" width="${colAWidth}" customWidth="1"/>
    <col min="2" max="2" width="${colBWidth}" customWidth="1"/>
    <col min="3" max="3" width="${colCWidth}" customWidth="1"/>
  </cols>
  <sheetData>${rowsXml.join('')}</sheetData>
  <mergeCells count="2">
    <mergeCell ref="A1:C1"/>
    <mergeCell ref="A2:C2"/>
  </mergeCells>
  <pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
  <pageSetup orientation="landscape"/>
</worksheet>`
}

function buildSampleDataSheetXml(resourceWps: BillingTemplateWorkPackage[], serviceWps: BillingTemplateWorkPackage[]) {
  const colTags = UPLOAD_HEADERS
    .map((header, index) => `<col min="${index + 1}" max="${index + 1}" width="${header.width}" customWidth="1"/>`)
    .join('')

  const headerCells = UPLOAD_HEADERS
    .map((header, index) => inlineCell(`${columnLetter(index)}1`, header.label, 1))
    .join('')

  const pickRes = (index: number, fallbackLabel: string, fallbackRev: number) => {
    const wp = resourceWps[index]
    if (!wp) return { label: fallbackLabel, plannedRevenue: fallbackRev }
    const rev = typeof wp.plannedRevenue === 'number' && Number.isFinite(wp.plannedRevenue) ? Math.round(wp.plannedRevenue * 100) / 100 : 0
    return { label: formatBillingWorkPackageLabel(wp), plannedRevenue: rev }
  }
  const pickSvc = (index: number, fallbackLabel: string, fallbackRev: number) => {
    const wp = serviceWps[index]
    if (!wp) return { label: fallbackLabel, plannedRevenue: fallbackRev }
    const rev = typeof wp.plannedRevenue === 'number' && Number.isFinite(wp.plannedRevenue) ? Math.round(wp.plannedRevenue * 100) / 100 : 0
    return { label: formatBillingWorkPackageLabel(wp), plannedRevenue: rev }
  }

  const r0 = pickRes(0, 'WP1 - Resource Package 1', 10000)
  const r1 = pickRes(1, 'WP2 - Resource Package 2', 20000)
  const r2 = pickRes(2, 'WP3 - Fixed Milestone Package', 40000)
  const r3 = pickRes(3, 'WP4 - Fixed Delivery Package', 50000)
  const r4 = pickRes(4, 'WP5 - Monthly Support Package', 25000)
  const s0 = pickSvc(0, 'WP6 - Service Usage Package', 15000)

  const sampleRows: Array<{ item: number; contractType: string; wp: string; plannedRevenue: number; status: string; style: number; amtStyle: number }> = [
    { item: 1, contractType: 'T&M', wp: r0.label, plannedRevenue: r0.plannedRevenue, status: 'Open', style: 8, amtStyle: 12 },
    { item: 1, contractType: 'T&M', wp: r1.label, plannedRevenue: r1.plannedRevenue, status: 'Open', style: 8, amtStyle: 12 },
    { item: 2, contractType: 'Fixed', wp: r2.label, plannedRevenue: r2.plannedRevenue, status: 'Open', style: 9, amtStyle: 13 },
    { item: 2, contractType: 'Fixed', wp: r3.label, plannedRevenue: r3.plannedRevenue, status: 'Open', style: 9, amtStyle: 13 },
    { item: 3, contractType: 'Periodic Service', wp: r4.label, plannedRevenue: r4.plannedRevenue, status: 'Open', style: 10, amtStyle: 14 },
    { item: 4, contractType: 'Usage based', wp: s0.label, plannedRevenue: s0.plannedRevenue, status: 'Open', style: 11, amtStyle: 15 },
  ]

  const rowsXml = [
    `<row r="1" ht="34" customHeight="1">${headerCells}</row>`,
    ...sampleRows.map((entry, idx) => {
      const r = idx + 2
      return `<row r="${r}" ht="22" customHeight="1">${[
        numberCell(`A${r}`, entry.item, entry.style),
        inlineCell(`B${r}`, entry.contractType, entry.style),
        inlineCell(`C${r}`, entry.wp, entry.style),
        numberCell(`D${r}`, entry.plannedRevenue, 19),
        inlineCell(`E${r}`, entry.status, billingItemStatusStyleIndex(entry.status)),
      ].join('')}</row>`
    }),
  ]

  const lastRow = sampleRows.length + 1
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  <dimension ref="A1:E${lastRow}"/>
  <sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="22"/>
  <cols>${colTags}</cols>
  <sheetData>${rowsXml.join('')}</sheetData>
  <autoFilter ref="A1:E${lastRow}"/>
  <pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
  <pageSetup orientation="landscape"/>
</worksheet>`
}

function buildWorkPackagesReferenceSheetXml(workPackages: BillingTemplateWorkPackage[], projectCurrency: string) {
  const headers = [
    { label: 'S.No', width: 10 },
    { label: 'WP ID', width: 22 },
    { label: 'WP Name', width: 38 },
    { label: 'WP Type', width: 20 },
    { label: 'Billing Status', width: 30 },
    { label: 'Dropdown Value', width: 48 },
    { label: 'Planned Revenue', width: 24 },
    { label: 'Project Currency', width: 20 },
  ]
  const colTags = headers.map((h, i) => `<col min="${i + 1}" max="${i + 1}" width="${h.width}" customWidth="1"/>`).join('')
  const headerCells = headers.map((h, i) => inlineCell(`${columnLetter(i)}1`, h.label, 1)).join('')

  const rowsXml = [
    `<row r="1" ht="30" customHeight="1">${headerCells}</row>`,
    ...workPackages.map((wp, idx) => {
      const r = idx + 2
      const serviceWp = isServiceWorkPackageType(wp.type, wp.name)
      const statusText = wp.assignedToItem ? `Assigned (Billing Item #${wp.assignedToItem})` : 'Available'
      const statusStyle = wp.assignedToItem ? 18 : 16
      const dropdownLabel = formatBillingWorkPackageLabel(wp)
      const revenueCell = typeof wp.plannedRevenue === 'number' && Number.isFinite(wp.plannedRevenue)
        ? numberCell(`G${r}`, Math.round(wp.plannedRevenue * 100) / 100, 3)
        : numberCell(`G${r}`, 0, 3)
      return `<row r="${r}" ht="22" customHeight="1">${[
        numberCell(`A${r}`, idx + 1, 2),
        inlineCell(`B${r}`, wp.id, 2),
        inlineCell(`C${r}`, wp.name, 2),
        inlineCell(`D${r}`, serviceWp ? 'Service-Based' : 'Resource-Based', 2),
        inlineCell(`E${r}`, statusText, statusStyle),
        inlineCell(`F${r}`, dropdownLabel, 2),
        revenueCell,
        inlineCell(`H${r}`, projectCurrency, 2),
      ].join('')}</row>`
    }),
  ]

  const lastRow = Math.max(2, workPackages.length + 1)
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  <dimension ref="A1:H${lastRow}"/>
  <sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="22"/>
  <cols>${colTags}</cols>
  <sheetData>${rowsXml.join('')}</sheetData>
  <autoFilter ref="A1:H${lastRow}"/>
  <pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
  <pageSetup orientation="landscape"/>
</worksheet>`
}

type HiddenListColumn = {
  header: string
  namedRange: string
  values: string[]
}

function buildDropdownValuesSheetXml(columns: HiddenListColumn[]) {
  const maxRows = Math.max(2, ...columns.map(col => col.values.length + 1))
  const lastCol = columnLetter(columns.length - 1)
  const colTags = columns.map((_, i) => `<col min="${i + 1}" max="${i + 1}" width="40" customWidth="1"/>`).join('')
  const headerCells = columns.map((col, i) => inlineCell(`${columnLetter(i)}1`, col.header, 1)).join('')

  const rowsXml = [`<row r="1" ht="26" customHeight="1">${headerCells}</row>`]
  for (let r = 2; r <= maxRows; r += 1) {
    const cells: string[] = []
    columns.forEach((col, colIndex) => {
      const value = col.values[r - 2]
      if (value !== undefined) {
        cells.push(inlineCell(`${columnLetter(colIndex)}${r}`, value, 2))
      }
    })
    if (cells.length) {
      rowsXml.push(`<row r="${r}" ht="20" customHeight="1">${cells.join('')}</row>`)
    }
  }

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  <dimension ref="A1:${lastCol}${maxRows}"/>
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="20"/>
  <cols>${colTags}</cols>
  <sheetData>${rowsXml.join('')}</sheetData>
</worksheet>`
}

function buildTemplateWorkbookXml(hiddenColumns: HiddenListColumn[]) {
  const definedNames = hiddenColumns.map((col, idx) => {
    const letter = columnLetter(idx)
    const endRow = Math.max(2, col.values.length + 1)
    return `    <definedName name="${col.namedRange}">'Dropdown Values'!$${letter}$2:$${letter}$${endRow}</definedName>`
  }).join('\n')

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <bookViews><workbookView xWindow="0" yWindow="0" windowWidth="24000" windowHeight="14000"/></bookViews>
  <sheets>
    <sheet name="Upload Data" sheetId="1" r:id="rId1"/>
    <sheet name="Legend" sheetId="2" r:id="rId2"/>
    <sheet name="Sample Data" sheetId="3" r:id="rId3"/>
    <sheet name="Project Work Packages" sheetId="4" r:id="rId4"/>
    <sheet name="Dropdown Values" sheetId="5" state="hidden" r:id="rId5"/>
  </sheets>
  <definedNames>
${definedNames}
  </definedNames>
  <calcPr calcId="191029" fullCalcOnLoad="1" forceFullCalc="1"/>
</workbook>`
}

function buildBillingWorkbookInternal(input: BillingTemplateInput, resultRows?: BillingResultExportRow[]): Uint8Array {
  const projectId = String(input.projectId || 'Project').trim()
  const projectCurrency = String(input.projectCurrency || 'INR').trim() || 'INR'
  const sortedWps = [...(input.workPackages || [])].filter(wp => wp.id.trim())
  const availableWps = sortedWps.filter(wp => !wp.assignedToItem)
  const resourceWpObjs = availableWps.filter(wp => !isServiceWorkPackageType(wp.type, wp.name))
  const serviceWpObjs = availableWps.filter(wp => isServiceWorkPackageType(wp.type, wp.name))
  const resourceWps = resourceWpObjs.map(formatBillingWorkPackageLabel)
  const serviceWps = serviceWpObjs.map(formatBillingWorkPackageLabel)
  const allAvailableWps = availableWps.map(formatBillingWorkPackageLabel)

  const allValues = allAvailableWps.length ? allAvailableWps : [NO_UNASSIGNED_ANY_WP]
  const resourceValues = resourceWps.length ? resourceWps : [NO_UNASSIGNED_RESOURCE_WP]
  const serviceValues = serviceWps.length ? serviceWps : [NO_UNASSIGNED_SERVICE_WP]

  const normStatusKey = (raw: string) => {
    const trimmed = String(raw || '').trim()
    return /^\d+$/.test(trimmed) ? (trimmed.replace(/^0+/, '') || '0') : trimmed
  }
  const statusEntriesMap = new Map<string, { sapItemNumber: string; status: string }>()
  for (const row of input.existingRows || []) {
    const key = normStatusKey(row.sapItemNumber)
    if (key && !statusEntriesMap.has(key)) {
      statusEntriesMap.set(key, { sapItemNumber: key, status: String(row.status || 'Open').trim() || 'Open' })
    }
  }
  for (const item of input.existingItemStatuses || []) {
    const key = normStatusKey(item.sapItemNumber)
    if (key) {
      statusEntriesMap.set(key, { sapItemNumber: key, status: String(item.status || 'Open').trim() || 'Open' })
    }
  }
  const existingItemStatuses = [...statusEntriesMap.values()]

  const hiddenColumns: HiddenListColumn[] = [
    {
      header: 'Contract Types',
      namedRange: 'ContractTypes',
      values: [...BILLING_CONTRACT_TYPE_OPTIONS],
    },
    {
      header: 'All Unassigned Work Packages',
      namedRange: 'WP_All',
      values: allValues,
    },
    {
      header: 'Resource-Based Work Packages',
      namedRange: 'WP_Resource',
      values: resourceValues,
    },
    {
      header: 'Service-Based Work Packages',
      namedRange: 'WP_Service',
      values: serviceValues,
    },
    {
      header: 'Existing SAP Item #',
      namedRange: 'ExistingBillingItemNos',
      values: existingItemStatuses.map(item => item.sapItemNumber),
    },
    {
      header: 'Existing SAP Status',
      namedRange: 'ExistingBillingStatuses',
      values: existingItemStatuses.map(item => item.status),
    },
  ]

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet4.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet5.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`

  const workbookRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet4.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet5.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`

  const files: Record<string, Uint8Array> = {
    '[Content_Types].xml': encoder.encode(contentTypesXml),
    '_rels/.rels': encoder.encode(rootRelsXml),
    'xl/workbook.xml': encoder.encode(buildTemplateWorkbookXml(hiddenColumns)),
    'xl/_rels/workbook.xml.rels': encoder.encode(workbookRelsXml),
    'xl/styles.xml': encoder.encode(buildStylesXml()),
    'xl/worksheets/sheet1.xml': encoder.encode(buildUploadDataSheetXml(sortedWps.length, existingItemStatuses.length, resultRows, input.existingRows)),
    'xl/worksheets/sheet2.xml': encoder.encode(buildLegendSheetXml(projectId, projectCurrency)),
    'xl/worksheets/sheet3.xml': encoder.encode(buildSampleDataSheetXml(resourceWpObjs, serviceWpObjs)),
    'xl/worksheets/sheet4.xml': encoder.encode(buildWorkPackagesReferenceSheetXml(sortedWps, projectCurrency)),
    'xl/worksheets/sheet5.xml': encoder.encode(buildDropdownValuesSheetXml(hiddenColumns)),
  }

  return zipSync(files, { level: 6 })
}

export function buildBillingTemplateWorkbook(input: BillingTemplateInput): Uint8Array {
  return buildBillingWorkbookInternal(input)
}

export function buildBillingResultWorkbook(input: BillingTemplateInput, rows: BillingResultExportRow[]): Uint8Array {
  return buildBillingWorkbookInternal(input, rows)
}
