import { zipSync } from 'fflate'
import type { Option, ProjectMasterData, WorkPackageDemandDetailsResponse } from '../services/projectService'

export const DEMAND_BUSINESS_UNITS = [
  { code: '01', label: 'UPG' },
  { code: '02', label: 'Conduent' },
  { code: '03', label: 'Convergence' },
  { code: '04', label: 'Fiserv' },
  { code: '05', label: 'FTS' },
  { code: '06', label: 'Govt' },
  { code: '07', label: 'Healthcare' },
  { code: '08', label: 'MDE' },
  { code: '09', label: 'Nokia Plus' },
  { code: '10', label: 'TMH' },
  { code: '11', label: 'Talent' },
  { code: '12', label: 'Turbify' },
  { code: '13', label: 'Zyter' },
] as const

export const NO_MAPPED_DELIVERY_ORG_LABEL = '(No delivery organizations mapped)'

export type DemandTemplateWorkPackage = {
  id: string
  name: string
  type?: string
}

export type DemandTemplateInput = {
  projectId: string
  workPackages: DemandTemplateWorkPackage[]
  masterData: ProjectMasterData | null
  workItems: WorkPackageDemandDetailsResponse['workItems']
}

export type DemandResultExportRow = {
  sourceRow: number
  demandType: string
  type: 'team' | 'additional' | 'expense'
  workPackageId: string
  workPackageName?: string
  resourceId: string
  resourceName?: string
  deliveryServiceOrg: string
  deliveryServiceOrgName?: string
  workItem: string
  workItemName?: string
  plannedEffort: string
  billingControlCategory: string
  quantity: string
  expenseCost: string
  expenseRevenue: string
  calculatedCost?: string
  calculatedRevenue?: string
  status?: string
  reason?: string
}

const encoder = new TextEncoder()
const MAX_INPUT_ROWS = 500
const VALIDATION_LAST_ROW = 1000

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
  const text = (raw || '').trim()
  if (!text) return `<c r="${address}"${style != null ? ` s="${style}"` : ''}/>`
  const parsed = Number(text)
  if (Number.isFinite(parsed) && text !== '') return numberCell(address, parsed, style)
  return inlineCell(address, text, style)
}

function uniqueStrings(values: string[]) {
  const seen = new Set<string>()
  const result: string[] = []
  for (const raw of values) {
    const value = raw.trim()
    if (!value) continue
    const key = value.toLowerCase()
    if (seen.has(key)) continue
    seen.add(key)
    result.push(value)
  }
  return result
}

function sanitizeNamedRangeSuffix(label: string) {
  return label.trim().replace(/\s+/g, '_').replace(/[^A-Za-z0-9_]/g, '_')
}

/** Shows clean display names in Excel dropdowns (falls back to code only if name is missing). */
function formatOptionNames(options: Option[] | undefined) {
  return uniqueStrings((options || []).map(option => (option.name || option.code || '').trim()))
}

function buildWorkPackageLabelEntries(workPackages: DemandTemplateWorkPackage[]) {
  const nameCounts = new Map<string, number>()
  for (const item of workPackages) {
    const key = (item.name || item.id).trim().toLowerCase()
    nameCounts.set(key, (nameCounts.get(key) || 0) + 1)
  }
  const seen = new Set<string>()
  const entries: Array<{ label: string; isService: boolean }> = []
  for (const item of workPackages) {
    const name = (item.name || '').trim()
    const id = (item.id || '').trim()
    const rawLabel = !name ? id : ((nameCounts.get(name.toLowerCase()) || 0) > 1 && id ? `${name} (${id})` : name)
    const label = rawLabel.trim()
    if (!label) continue
    const key = label.toLowerCase()
    if (seen.has(key)) continue
    seen.add(key)
    const normalizedType = String(item.type || '').trim().toLowerCase()
    const isService = normalizedType === 'service' || normalizedType === 'u'
    entries.push({ label, isService })
  }
  return entries
}

function buildContentTypesXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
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
}

function buildRootRelsXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
}

function buildWorkbookRelsXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet4.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`
}

/**
 * Exact Rev8 color palette & typography:
 * - Header / Banner Navy: #17365D
 * - Role (Ultra-Light Aqua): #EDF7F6
 * - Additional Resource (Ultra-Light Yellow): #FDF8E7
 * - Expense (Ultra-Light Lavender): #F1EDF8
 * - Disabled / Not Applicable Light White: #F2F2F2
 * - Soft Note Yellow: #FFF2CC
 * - Legend Divider Border: #B7C9D6
 */
function buildStylesXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="8">
    <font><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/><family val="2"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>
    <font><b/><sz val="13"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>
    <font><b/><sz val="11"/><color rgb="FF17365D"/><name val="Calibri"/><family val="2"/></font>
    <font><b/><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/><family val="2"/></font>
    <font><sz val="11"/><color rgb="FF6B7280"/><name val="Calibri"/><family val="2"/></font>
    <font><b/><sz val="11"/><color rgb="FF1E4620"/><name val="Calibri"/><family val="2"/></font>
    <font><b/><sz val="11"/><color rgb="FF9C0006"/><name val="Calibri"/><family val="2"/></font>
  </fonts>
  <fills count="10">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF17365D"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEDF7F6"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFDF8E7"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF1EDF8"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE2F0D9"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFCE4D6"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="3">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border><left/><right/><top/><bottom style="thin"><color rgb="FFB7C9D6"/></bottom><diagonal/></border>
    <border>
      <left style="thin"><color indexed="64"/></left>
      <right style="thin"><color indexed="64"/></right>
      <top style="thin"><color indexed="64"/></top>
      <bottom style="thin"><color indexed="64"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="18">
    <!-- 0: Default unlocked -->
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>
    <!-- 1: Header Navy (locked) -->
    <xf numFmtId="0" fontId="1" fillId="2" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <!-- 2: Editable Input Cell (unlocked) -->
    <xf numFmtId="0" fontId="0" fillId="0" borderId="2" xfId="0" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="0"/></xf>
    <!-- 3: Legend Title Banner -->
    <xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <!-- 4: Legend Label -->
    <xf numFmtId="0" fontId="3" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <!-- 5: Legend Section Header -->
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <!-- 6: Legend Swatch Blue -->
    <xf numFmtId="0" fontId="4" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <!-- 7: Legend Swatch Green -->
    <xf numFmtId="0" fontId="4" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <!-- 8: Legend Swatch Orange -->
    <xf numFmtId="0" fontId="4" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <!-- 9: Legend Body -->
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <!-- 10: Role Row Editable (unlocked) -->
    <xf numFmtId="0" fontId="0" fillId="4" borderId="2" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="0"/></xf>
    <!-- 11: Additional Resource Row Editable (unlocked) -->
    <xf numFmtId="0" fontId="0" fillId="5" borderId="2" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="0"/></xf>
    <!-- 12: Expense Row Editable (unlocked) -->
    <xf numFmtId="0" fontId="0" fillId="6" borderId="2" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="0"/></xf>
    <!-- 13: Legend Soft Note Yellow -->
    <xf numFmtId="0" fontId="4" fillId="3" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <!-- 14: Light White Locked / Disabled Cell (locked) -->
    <xf numFmtId="0" fontId="5" fillId="7" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <!-- 15: Result Status Success (locked, soft green) -->
    <xf numFmtId="0" fontId="6" fillId="8" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <!-- 16: Result Status Failed (locked, soft red/peach) -->
    <xf numFmtId="0" fontId="7" fillId="9" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <!-- 17: Result Reason / Other Status (locked, light white #F2F2F2) -->
    <xf numFmtId="0" fontId="0" fillId="7" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="1"/></xf>
  </cellXfs>
  <dxfs count="4">
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFEDF7F6"/><bgColor rgb="FFEDF7F6"/></patternFill></fill></dxf>
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFDF8E7"/><bgColor rgb="FFFDF8E7"/></patternFill></fill></dxf>
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFF1EDF8"/><bgColor rgb="FFF1EDF8"/></patternFill></fill></dxf>
    <dxf><font><color rgb="FF6B7280"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor rgb="FFF2F2F2"/></patternFill></fill></dxf>
  </dxfs>
</styleSheet>`
}

type MasterColumn = {
  header: string
  definedName: string
  values: string[]
  width?: number
}

const UPLOAD_HEADERS = [
  { label: 'Demand Type *', width: 30 },
  { label: 'Work Package', width: 28 },
  { label: 'Resource Type / Additional Resource Type / Expense Type *', width: 42 },
  { label: 'Delivery Organization *', width: 28 },
  { label: 'Work Item', width: 28 },
  { label: 'Effort (Planned)', width: 18 },
  { label: 'Billing Control Category *', width: 28 },
  { label: 'Quantity *', width: 15 },
  { label: 'Cost', width: 18 },
  { label: 'Revenue', width: 18 },
] as const

const RESULT_EXTRA_HEADERS = [
  { label: 'Status', width: 16 },
  { label: 'Reason', width: 48 },
] as const

function buildLegendSheetXml(projectId: string, counts: { workPackages: number; serviceWorkPackages: number; roles: number; additional: number; expenses: number; orgs: number; workItems: number }) {
  const rowsXml = [
    `<row r="1" ht="32" customHeight="1">${inlineCell('A1', 'CUSTOMER PROJECT – DEMAND UPLOAD TEMPLATE', 3)}${inlineCell('B1', '', 3)}${inlineCell('C1', '', 3)}</row>`,
    `<row r="2" ht="28" customHeight="1">${inlineCell('A2', `One Upload Data sheet is used for Role, Additional Resource and Expense records. (Project: ${projectId || 'Current Project'})`, 4)}${inlineCell('B2', '', 4)}${inlineCell('C2', '', 4)}</row>`,
    `<row r="3" ht="14" customHeight="1"/>`,
    `<row r="4" ht="32" customHeight="1">${inlineCell('A4', 'Colour', 5)}${inlineCell('B4', 'Demand Type', 5)}${inlineCell('C4', 'Applicable fields / rules', 5)}</row>`,
    `<row r="5" ht="38" customHeight="1">${inlineCell('A5', 'Light Aqua', 6)}${inlineCell('B5', 'Role', 9)}${inlineCell('C5', 'A:G and I:J highlighted. Effort (Planned) > 0 in column F is mandatory. Cost (I) and Revenue (J) are optional (enter to save custom rate, or leave blank to fetch from SAP). Quantity (H) is light white and blocked.', 9)}</row>`,
    `<row r="6" ht="38" customHeight="1">${inlineCell('A6', 'Light Yellow', 7)}${inlineCell('B6', 'Additional Resource', 9)}${inlineCell('C6', 'A:E and G:J highlighted. Quantity (> 0) in column H is mandatory. Cost (I) and Revenue (J) are optional (enter to save custom rate, or leave blank to fetch from SAP). Effort (F) is light white and blocked.', 9)}</row>`,
    `<row r="7" ht="38" customHeight="1">${inlineCell('A7', 'Light Lavender', 8)}${inlineCell('B7', 'Expense', 9)}${inlineCell('C7', 'A:C, G and I:J highlighted. Cost (> 0) in column I is mandatory; Revenue (>= 0) in column J is optional. Delivery Org (D), Work Item (E), Effort (F) and Quantity (H) are light white and blocked.', 9)}</row>`,
    `<row r="8" ht="14" customHeight="1"/>`,
    `<row r="9" ht="28" customHeight="1">${inlineCell('A9', 'Dropdowns & Parity Rules (Same as Manual Entry)', 5)}${inlineCell('B9', '', 5)}${inlineCell('C9', '', 5)}</row>`,
    `<row r="10" ht="26" customHeight="1">${inlineCell('A10', 'Demand Type *', 4)}${inlineCell('B10', 'Role / Additional Resource / Expense', 9)}${inlineCell('C10', 'Automatically filters column C dropdown, highlights applicable columns, and grays out & blocks non-applicable columns.', 9)}</row>`,
    `<row r="11" ht="28" customHeight="1">${inlineCell('A11', 'Work Package', 4)}${inlineCell('B11', `${counts.workPackages} Work Package(s) (${counts.serviceWorkPackages} Service Based)`, 9)}${inlineCell('C11', 'Required for every row. Both Resource Based and Service Based work packages support Team, Additional Resource, and Expense demands.', 9)}</row>`,
    `<row r="12" ht="32" customHeight="1">${inlineCell('A12', 'Resource Type / Additional Resource Type / Expense Type *', 4)}${inlineCell('B12', `${counts.roles} Roles · ${counts.additional} Additional Resources · ${counts.expenses} Expenses`, 9)}${inlineCell('C12', 'Cascades automatically based on selected Demand Type in column A.', 9)}</row>`,
    `<row r="13" ht="26" customHeight="1">${inlineCell('A13', 'Delivery Organization *', 4)}${inlineCell('B13', `${counts.orgs} Delivery Organizations`, 9)}${inlineCell('C13', 'Required for Role and Additional Resource only. Blocked and grayed out for Expense.', 9)}</row>`,
    `<row r="14" ht="26" customHeight="1">${inlineCell('A14', 'Work Item', 4)}${inlineCell('B14', `${counts.workItems} Work Item(s)`, 9)}${inlineCell('C14', 'Optional for Role and Additional Resource only. Blocked and grayed out for Expense.', 9)}</row>`,
    `<row r="15" ht="30" customHeight="1">${inlineCell('A15', 'Billing Control Category *', 4)}${inlineCell('B15', 'Billable / Non-Billable', 9)}${inlineCell('C15', 'Mandatory for all rows. Both Billable and Non-Billable are allowed for Resource Based and Service Based work packages.', 9)}</row>`,
    `<row r="16" ht="14" customHeight="1"/>`,
    `<row r="17" ht="36" customHeight="1">${inlineCell('A17', 'Mandatory fields & Results', 13)}${inlineCell('B17', 'Fill only the Upload Data sheet. Select names from dropdowns — codes are mapped automatically on upload. Downloaded result files lock succeeded rows so you can fix only Failed rows and re-upload.', 13)}${inlineCell('C17', '', 13)}</row>`,
  ]

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  <dimension ref="A1:C17"/>
  <sheetViews><sheetView showGridLines="0" workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="15"/>
  <cols>
    <col min="1" max="1" width="44" customWidth="1"/>
    <col min="2" max="2" width="44" customWidth="1"/>
    <col min="3" max="3" width="96" customWidth="1"/>
  </cols>
  <sheetData>${rowsXml.join('')}</sheetData>
  <mergeCells count="4">
    <mergeCell ref="A1:C1"/>
    <mergeCell ref="A2:C2"/>
    <mergeCell ref="A9:C9"/>
    <mergeCell ref="B17:C17"/>
  </mergeCells>
  <pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
  <pageSetup orientation="landscape"/>
</worksheet>`
}

function buildUploadDataSheetXml(resultRows?: DemandResultExportRow[]) {
  const includeResults = Array.isArray(resultRows)
  const headers = includeResults ? [...UPLOAD_HEADERS, ...RESULT_EXTRA_HEADERS] : [...UPLOAD_HEADERS]
  const lastColLetter = columnLetter(headers.length - 1)
  const populatedCount = resultRows?.length || 0
  const lastRow = Math.max(MAX_INPUT_ROWS + 1, populatedCount + 1)

  const colTags = headers
    .map((header, index) => `<col min="${index + 1}" max="${index + 1}" width="${header.width}" customWidth="1"/>`)
    .join('')

  const headerCells = headers
    .map((header, index) => inlineCell(`${columnLetter(index)}1`, header.label, 1))
    .join('')

  const rowsXml: string[] = [`<row r="1" ht="43.9" customHeight="1">${headerCells}</row>`]

  if (resultRows && resultRows.length) {
    resultRows.forEach((row, index) => {
      const r = index + 2
      const normStatus = (row.status || '').trim().toLowerCase()
      const isSucceeded = normStatus === 'success'
      const activeStyle = isSucceeded ? 14 : (row.type === 'team' ? 10 : row.type === 'additional' ? 11 : 12)
      const inactiveStyle = isSucceeded ? 14 : 2
      const statusStyle = isSucceeded ? 15 : normStatus === 'failed' ? 16 : 17
      const workPackageDisplay = row.workPackageName || row.workPackageId || ''
      const resourceDisplay = row.resourceName || row.resourceId || ''
      const deliveryOrgDisplay = row.type === 'expense' ? '' : (row.deliveryServiceOrgName || row.deliveryServiceOrg || '')
      const workItemDisplay = row.type === 'expense' ? '' : (row.workItemName || row.workItem || '')
      const costDisplay = row.expenseCost || ''
      const revenueDisplay = row.expenseRevenue || ''

      const cells = [
        inlineCell(`A${r}`, row.demandType || (row.type === 'team' ? 'Role' : row.type === 'additional' ? 'Additional Resource' : 'Expense'), activeStyle),
        inlineCell(`B${r}`, workPackageDisplay, activeStyle),
        inlineCell(`C${r}`, resourceDisplay, activeStyle),
        inlineCell(`D${r}`, deliveryOrgDisplay, row.type === 'expense' ? inactiveStyle : activeStyle),
        inlineCell(`E${r}`, workItemDisplay, row.type === 'expense' ? inactiveStyle : activeStyle),
        numericOrInlineCell(`F${r}`, row.type === 'team' ? row.plannedEffort : '', row.type === 'team' ? activeStyle : inactiveStyle),
        inlineCell(`G${r}`, row.billingControlCategory || '', activeStyle),
        numericOrInlineCell(`H${r}`, row.type === 'additional' ? row.quantity : '', row.type === 'additional' ? activeStyle : inactiveStyle),
        numericOrInlineCell(`I${r}`, costDisplay, activeStyle),
        numericOrInlineCell(`J${r}`, revenueDisplay, activeStyle),
        inlineCell(`K${r}`, row.status || '', statusStyle),
        inlineCell(`L${r}`, row.reason || '', 17),
      ]
      rowsXml.push(`<row r="${r}" ht="25.2" customHeight="1">${cells.join('')}</row>`)
    })
  }

  for (let rowNumber = populatedCount + 2; rowNumber <= lastRow; rowNumber += 1) {
    const cells = headers.map((_, colIndex) => `<c r="${columnLetter(colIndex)}${rowNumber}" s="${colIndex >= 10 ? 17 : 2}"/>`).join('')
    rowsXml.push(`<row r="${rowNumber}" ht="25.2" customHeight="1">${cells}</row>`)
  }

  const validationEndRow = Math.max(VALIDATION_LAST_ROW, lastRow)
  const roleCfSqref = `A2:G${validationEndRow} I2:J${validationEndRow}`
  const roleGraySqref = `H2:H${validationEndRow}`
  const additionalCfSqref = `A2:E${validationEndRow} G2:J${validationEndRow}`
  const additionalGraySqref = `F2:F${validationEndRow}`
  const expenseCfSqref = `A2:C${validationEndRow} G2:G${validationEndRow} I2:J${validationEndRow}`
  const expenseGraySqref = `D2:F${validationEndRow} H2:H${validationEndRow}`

  const cfCondition = (typeLabel: string) => includeResults
    ? `AND($K2&lt;&gt;"Success",$A2="${typeLabel}")`
    : `$A2="${typeLabel}"`

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  <dimension ref="A1:${lastColLetter}${lastRow}"/>
  <sheetViews><sheetView showGridLines="0" tabSelected="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="14.45"/>
  <cols>${colTags}</cols>
  <sheetData>${rowsXml.join('')}</sheetData>
  <sheetProtection sheet="1" objects="1" scenarios="1" formatColumns="0" formatRows="0" sort="0" autoFilter="0"/>
  <autoFilter ref="A1:${lastColLetter}${lastRow}"/>
  <conditionalFormatting sqref="${roleCfSqref}">
    <cfRule type="expression" dxfId="0" priority="1" stopIfTrue="1"><formula>${cfCondition('Role')}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="${roleGraySqref}">
    <cfRule type="expression" dxfId="3" priority="2" stopIfTrue="1"><formula>${cfCondition('Role')}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="${additionalCfSqref}">
    <cfRule type="expression" dxfId="1" priority="3" stopIfTrue="1"><formula>${cfCondition('Additional Resource')}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="${additionalGraySqref}">
    <cfRule type="expression" dxfId="3" priority="4" stopIfTrue="1"><formula>${cfCondition('Additional Resource')}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="${expenseCfSqref}">
    <cfRule type="expression" dxfId="2" priority="5" stopIfTrue="1"><formula>${cfCondition('Expense')}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="${expenseGraySqref}">
    <cfRule type="expression" dxfId="3" priority="6" stopIfTrue="1"><formula>${cfCondition('Expense')}</formula></cfRule>
  </conditionalFormatting>
  <dataValidations count="10">
    <dataValidation type="list" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Invalid selection" error="Please select Role, Additional Resource, or Expense from the dropdown." sqref="A2:A${validationEndRow}">
      <formula1>DemandType_List</formula1>
    </dataValidation>
    <dataValidation type="list" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Invalid Work Package" error="Select a valid Work Package from the dropdown." sqref="B2:B${validationEndRow}">
      <formula1>WP_List</formula1>
    </dataValidation>
    <dataValidation type="list" errorStyle="warning" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Check selection" error="Select a matching value from the dropdown." sqref="C2:C${validationEndRow}">
      <formula1>INDIRECT(IF($A2="","DT_All","DT_"&amp;SUBSTITUTE($A2," ","_")))</formula1>
    </dataValidation>
    <dataValidation type="list" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Delivery Org Not Allowed" error="Delivery Organization is allowed ONLY for Role and Additional Resource rows. Leave blank for Expense." sqref="D2:D${validationEndRow}">
      <formula1>IF(OR($A2="Role",$A2="Additional Resource"),BU_All,DT_Empty)</formula1>
    </dataValidation>
    <dataValidation type="list" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Work Item Not Allowed / Invalid" error="Work Item is allowed ONLY for Role and Additional Resource rows. Leave blank for Expense." sqref="E2:E${validationEndRow}">
      <formula1>IF(OR($A2="Role",$A2="Additional Resource"),WorkItem_List,DT_Empty)</formula1>
    </dataValidation>
    <dataValidation type="custom" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Effort Not Allowed / Invalid" error="Effort (Planned) is allowed ONLY for Role rows (must be &gt; 0). Leave blank for Additional Resource and Expense." sqref="F2:F${validationEndRow}">
      <formula1>AND($A2="Role",ISNUMBER(F2),F2&gt;0)</formula1>
    </dataValidation>
    <dataValidation type="list" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Invalid Billing Category" error="Select Billable or Non-Billable from the dropdown." sqref="G2:G${validationEndRow}">
      <formula1>Billing_List</formula1>
    </dataValidation>
    <dataValidation type="custom" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Quantity Not Allowed / Invalid" error="Quantity is allowed ONLY for Additional Resource rows (must be &gt; 0). Leave blank for Role and Expense." sqref="H2:H${validationEndRow}">
      <formula1>AND($A2="Additional Resource",ISNUMBER(H2),H2&gt;0)</formula1>
    </dataValidation>
    <dataValidation type="custom" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Invalid Cost" error="Expense Cost must be greater than 0. For Role / Additional Resource, Cost must be 0 or greater (or leave blank to fetch from SAP)." sqref="I2:I${validationEndRow}">
      <formula1>IF($A2="Expense",AND(ISNUMBER(I2),I2&gt;0),AND(ISNUMBER(I2),I2&gt;=0))</formula1>
    </dataValidation>
    <dataValidation type="custom" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Invalid Revenue" error="Revenue must be 0 or greater. Leave blank to auto-fetch SAP rate (Role / Additional Resource) or 0 (Expense)." sqref="J2:J${validationEndRow}">
      <formula1>AND(ISNUMBER(J2),J2&gt;=0)</formula1>
    </dataValidation>
  </dataValidations>
  <pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
  <pageSetup orientation="landscape"/>
</worksheet>`
}

function buildSampleDataSheetXml(samples: {
  workPackage: string
  sampleBillingCategory: string
  deliveryOrg: string
  workItem: string
  teamRole: string
  additionalResource: string
  expenseType: string
}) {
  const colTags = UPLOAD_HEADERS
    .map((header, index) => `<col min="${index + 1}" max="${index + 1}" width="${header.width}" customWidth="1"/>`)
    .join('')

  const headerCells = UPLOAD_HEADERS
    .map((header, index) => inlineCell(`${columnLetter(index)}1`, header.label, 1))
    .join('')

  const rowsXml = [
    `<row r="1" ht="43.9" customHeight="1">${headerCells}</row>`,
    `<row r="2" ht="30" customHeight="1">${[
      inlineCell('A2', 'Role', 10),
      inlineCell('B2', samples.workPackage, 10),
      inlineCell('C2', samples.teamRole, 10),
      inlineCell('D2', samples.deliveryOrg, 10),
      inlineCell('E2', samples.workItem, 10),
      numberCell('F2', 100, 10),
      inlineCell('G2', samples.sampleBillingCategory, 10),
      inlineCell('H2', '', 14),
      inlineCell('I2', '', 10),
      inlineCell('J2', '', 10),
    ].join('')}</row>`,
    `<row r="3" ht="30" customHeight="1">${[
      inlineCell('A3', 'Additional Resource', 11),
      inlineCell('B3', samples.workPackage, 11),
      inlineCell('C3', samples.additionalResource, 11),
      inlineCell('D3', samples.deliveryOrg, 11),
      inlineCell('E3', samples.workItem, 11),
      inlineCell('F3', '', 14),
      inlineCell('G3', samples.sampleBillingCategory, 11),
      numberCell('H3', 1, 11),
      inlineCell('I3', '', 11),
      inlineCell('J3', '', 11),
    ].join('')}</row>`,
    `<row r="4" ht="30" customHeight="1">${[
      inlineCell('A4', 'Expense', 12),
      inlineCell('B4', samples.workPackage, 12),
      inlineCell('C4', samples.expenseType, 12),
      inlineCell('D4', '', 14),
      inlineCell('E4', '', 14),
      inlineCell('F4', '', 14),
      inlineCell('G4', samples.sampleBillingCategory, 12),
      inlineCell('H4', '', 14),
      numberCell('I4', 1000, 12),
      numberCell('J4', 1200, 12),
    ].join('')}</row>`,
  ]

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  <dimension ref="A1:J4"/>
  <sheetViews><sheetView showGridLines="0" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="14.45"/>
  <cols>${colTags}</cols>
  <sheetData>${rowsXml.join('')}</sheetData>
  <autoFilter ref="A1:J4"/>
  <pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
  <pageSetup orientation="landscape"/>
</worksheet>`
}

function buildHiddenListsSheetXml(columns: MasterColumn[]) {
  const maxRows = Math.max(2, ...columns.map(column => column.values.length + 1))
  const lastCol = columnLetter(columns.length - 1)
  const colTags = columns
    .map((column, index) => `<col min="${index + 1}" max="${index + 1}" width="${column.width || 28}" customWidth="1"/>`)
    .join('')

  const headerCells = columns
    .map((column, index) => inlineCell(`${columnLetter(index)}1`, column.header, 1))
    .join('')

  const rowsXml: string[] = [`<row r="1" ht="28" customHeight="1">${headerCells}</row>`]
  for (let rowIndex = 2; rowIndex <= maxRows; rowIndex += 1) {
    const cells: string[] = []
    columns.forEach((column, colIndex) => {
      const value = column.values[rowIndex - 2]
      if (value !== undefined) {
        cells.push(inlineCell(`${columnLetter(colIndex)}${rowIndex}`, value, 2))
      }
    })
    if (cells.length) {
      rowsXml.push(`<row r="${rowIndex}" ht="20" customHeight="1">${cells.join('')}</row>`)
    }
  }

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  <dimension ref="A1:${lastCol}${maxRows}"/>
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="18"/>
  <cols>${colTags}</cols>
  <sheetData>${rowsXml.join('')}</sheetData>
</worksheet>`
}

function buildWorkbookXml(columns: MasterColumn[]) {
  const definedNames = columns.map((column, index) => {
    const letter = columnLetter(index)
    const endRow = Math.max(2, column.values.length + 1)
    return `<definedName name="${column.definedName}">'_Lists'!$${letter}$2:$${letter}$${endRow}</definedName>`
  }).join('')

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <bookViews><workbookView activeTab="1"/></bookViews>
  <sheets>
    <sheet name="Legend" sheetId="1" r:id="rId1"/>
    <sheet name="Upload Data" sheetId="2" r:id="rId2"/>
    <sheet name="Sample Data" sheetId="3" r:id="rId3"/>
    <sheet name="_Lists" sheetId="4" state="veryHidden" r:id="rId4"/>
  </sheets>
  <definedNames>${definedNames}</definedNames>
  <calcPr calcId="191029" forceFullCalc="1"/>
</workbook>`
}

function buildDemandWorkbookInternal(input: DemandTemplateInput, resultRows?: DemandResultExportRow[]): Uint8Array {
  const { projectId, workPackages, masterData, workItems } = input
  const workPackageEntries = buildWorkPackageLabelEntries(workPackages)
  const workPackageValues = workPackageEntries.map(entry => entry.label)
  const serviceWorkPackageValues = workPackageEntries.filter(entry => entry.isService).map(entry => entry.label)
  const teamRoles = formatOptionNames(masterData?.teamRoles)
  const additionalResources = formatOptionNames(masterData?.additionalResourceTypes)
  const expenseTypes = formatOptionNames(masterData?.expenseTypes)
  const allResources = uniqueStrings([...teamRoles, ...additionalResources, ...expenseTypes])

  const divisions = masterData?.deliveryOrganizationDivisions || []
  const allDeliveryOrgs = uniqueStrings([
    ...divisions.map(item => (item.name || item.code || '').trim()),
    ...formatOptionNames(masterData?.orgIds),
  ])

  const workItemValues = uniqueStrings(
    workItems
      .filter(item => item.workItem && item.workItem.trim().toUpperCase() !== 'USR1')
      .map(item => (item.workItemName || item.workItem || '').trim()),
  )

  const buColumns: MasterColumn[] = DEMAND_BUSINESS_UNITS.map(bu => {
    const mapped = uniqueStrings(
      divisions
        .filter(item => item.division === bu.code)
        .map(item => (item.name || item.code || '').trim()),
    )
    const values = mapped.length
      ? mapped
      : divisions.length
        ? [NO_MAPPED_DELIVERY_ORG_LABEL]
        : (allDeliveryOrgs.length ? allDeliveryOrgs : [NO_MAPPED_DELIVERY_ORG_LABEL])
    return {
      header: `Delivery Orgs - ${bu.label}`,
      definedName: `BU_${sanitizeNamedRangeSuffix(bu.label)}`,
      values,
      width: 30,
    }
  })

  const masterColumns: MasterColumn[] = [
    { header: 'Demand Types', definedName: 'DemandType_List', values: ['Role', 'Additional Resource', 'Expense'], width: 22 },
    { header: 'Work Packages', definedName: 'WP_List', values: workPackageValues.length ? workPackageValues : ['Enter Work Package'], width: 32 },
    { header: 'All Resources & Expenses', definedName: 'DT_All', values: allResources.length ? allResources : ['Resource-Time'], width: 34 },
    { header: 'Roles (Team)', definedName: 'DT_Role', values: teamRoles.length ? teamRoles : ['Resource-Time'], width: 34 },
    { header: 'Additional Resources', definedName: 'DT_Additional_Resource', values: additionalResources.length ? additionalResources : ['Server'], width: 34 },
    { header: 'Expense Types', definedName: 'DT_Expense', values: expenseTypes.length ? expenseTypes : ['Accommodation'], width: 34 },
    { header: 'Delivery Organizations', definedName: 'BU_All', values: allDeliveryOrgs.length ? allDeliveryOrgs : [NO_MAPPED_DELIVERY_ORG_LABEL], width: 30 },
    { header: 'Work Items', definedName: 'WorkItem_List', values: workItemValues.length ? workItemValues : ['Analyze'], width: 26 },
    { header: 'Billing Categories', definedName: 'Billing_List', values: ['Billable', 'Non-Billable'], width: 20 },
    { header: 'Not Applicable', definedName: 'DT_Empty', values: [], width: 16 },
    { header: 'Business Units', definedName: 'BU_List', values: DEMAND_BUSINESS_UNITS.map(bu => bu.label), width: 20 },
    ...buColumns,
  ]

  const sampleOrgEntry = divisions[0] || masterData?.orgIds?.[0]
  const sampleOrg = sampleOrgEntry ? (sampleOrgEntry.name || sampleOrgEntry.code || '').trim() : ''
  const sampleWpEntry = workPackageEntries.find(entry => !entry.isService) || workPackageEntries[0]

  const files: Record<string, Uint8Array> = {
    '[Content_Types].xml': encoder.encode(buildContentTypesXml()),
    '_rels/.rels': encoder.encode(buildRootRelsXml()),
    'xl/workbook.xml': encoder.encode(buildWorkbookXml(masterColumns)),
    'xl/_rels/workbook.xml.rels': encoder.encode(buildWorkbookRelsXml()),
    'xl/styles.xml': encoder.encode(buildStylesXml()),
    'xl/worksheets/sheet1.xml': encoder.encode(buildLegendSheetXml(projectId, {
      workPackages: workPackageValues.length,
      serviceWorkPackages: serviceWorkPackageValues.length,
      roles: teamRoles.length,
      additional: additionalResources.length,
      expenses: expenseTypes.length,
      orgs: allDeliveryOrgs.length,
      workItems: workItemValues.length,
    })),
    'xl/worksheets/sheet2.xml': encoder.encode(buildUploadDataSheetXml(resultRows)),
    'xl/worksheets/sheet3.xml': encoder.encode(buildSampleDataSheetXml({
      workPackage: sampleWpEntry?.label || '',
      sampleBillingCategory: 'Billable',
      deliveryOrg: sampleOrg,
      workItem: workItemValues[0] || '',
      teamRole: teamRoles[0] || 'Resource-Time',
      additionalResource: additionalResources[0] || 'Server',
      expenseType: expenseTypes[0] || 'Accommodation',
    })),
    'xl/worksheets/sheet4.xml': encoder.encode(buildHiddenListsSheetXml(masterColumns)),
  }

  return zipSync(files, { level: 6 })
}

/** Generates a live Demand Set Bulk Upload .xlsx template (3 visible tabs: Legend, Upload Data, Sample Data; names-only dropdowns). */
export function createDemandTemplateWorkbook(input: DemandTemplateInput): Uint8Array {
  return buildDemandWorkbookInternal(input)
}

/** Generates a styled Demand Set Bulk Upload result .xlsx matching Team Lead Rev8 colors, names, dropdowns, and Status/Reason columns. */
export function createDemandResultWorkbook(input: DemandTemplateInput, rows: DemandResultExportRow[]): Uint8Array {
  return buildDemandWorkbookInternal(input, rows)
}
