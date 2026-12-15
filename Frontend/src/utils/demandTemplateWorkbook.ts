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

export type DemandTemplateExistingRow = {
  demandId: string
  demandType: 'Role' | 'Additional Resource' | 'Expense'
  type: 'team' | 'additional' | 'expense'
  workPackageId: string
  workPackageName?: string
  resourceId: string
  resourceName?: string
  deliveryServiceOrg?: string
  deliveryServiceOrgName?: string
  workItem?: string
  workItemName?: string
  plannedEffort?: string
  billingControlCategory: string
  quantity?: string
  expenseCost?: string
  expenseRevenue?: string
  isStaffed?: boolean
  hasAmbiguousSapKey?: boolean
}

export type DemandTemplateInput = {
  projectId: string
  projectStage?: string
  workPackages: DemandTemplateWorkPackage[]
  masterData: ProjectMasterData | null
  workItems: WorkPackageDemandDetailsResponse['workItems']
  existingDemands?: DemandTemplateExistingRow[]
}

export type DemandResultExportRow = {
  sourceRow: number
  action?: 'create' | 'update'
  demandId?: string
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
  isStaffed?: boolean
  hasAmbiguousSapKey?: boolean
  status?: string
  reason?: string
}

export type GroupedSapDemand = {
  demandId: string
  memberIds: string[]
  type: 'team' | 'additional' | 'expense'
  demandType: 'Role' | 'Additional Resource' | 'Expense'
  workPackageId: string
  workPackageName: string
  resourceId: string
  roleName: string
  deliveryServiceOrg: string
  deliveryServiceOrgName: string
  workItem: string
  billingControlCategory: 'Billable' | 'Non-Billable'
  effort: number
  totalCost: number
  totalRevenue: number
  costRate: number
  revenueRate: number
  costCurrency: string
  revenueCurrency: string
  unitOfMeasure: string
  isStaffed: boolean
  hasAmbiguousSapKey: boolean
  sapKey: {
    projectId: string
    workPackageId: string
    workPackageName: string
    resType: string
    resourceId: string
    workitem: string
    deliveryServiceOrg: string
  }
}

/**
 * Groups SAP monthly plan line items (YY1_CUSTPROJROLETYPES) into logical demands matching WorkPackageDetail.tsx,
 * computing deterministic Demand IDs, summed effort/totals, accurate per-unit rates (skipping 0-effort months),
 * staffing status, and ambiguous duplicate SAP key flags.
 */
export function groupSapDemandsForBulk(
  projectId: string,
  workPackageId: string,
  workPackageName: string,
  rawDemands: WorkPackageDemandDetailsResponse['team'] | undefined,
): GroupedSapDemand[] {
  const num = (v?: string | number | null) => {
    const n = Number(v)
    return Number.isFinite(n) ? n : 0
  }
  const groups = new Map<string, {
    type: 'team' | 'additional' | 'expense'
    resourceId: string
    roleName: string
    deliveryServiceOrg: string
    deliveryServiceOrgName: string
    workItem: string
    billing: 'Billable' | 'Non-Billable'
    effort: number
    totalCost: number
    totalRevenue: number
    directCostRate?: number
    directRevRate?: number
    costCurrency: string
    revenueCurrency: string
    unitOfMeasure: string
    isStaffed: boolean
    memberIds: Set<string>
    sapKey: GroupedSapDemand['sapKey']
  }>()

  for (const item of rawDemands || []) {
    const type: 'team' | 'additional' | 'expense' = item.type === 'additional' ? 'additional' : item.type === 'expense' ? 'expense' : 'team'
    const resourceId = String(item.resourceId || '').trim()
    const deliveryServiceOrg = (type === 'team' || type === 'additional') ? String(item.deliveryServiceOrg || '').trim() : ''
    const workItem = (type === 'team' || type === 'additional') ? String(item.workitem || '').trim() : ''
    const isNonBillable = Boolean(String(item.billingControlCategory || '').toLowerCase().includes('non'))
    const billing: 'Billable' | 'Non-Billable' = isNonBillable ? 'Non-Billable' : 'Billable'
    const groupKey = JSON.stringify([
      type,
      resourceId.toUpperCase(),
      deliveryServiceOrg.toUpperCase(),
      workItem.toUpperCase(),
      billing,
    ])
    const lineEffort = num(item.effort)
    const lineCost = num(item.expenseCost)
    const lineRev = num(item.expenseRevenue)
    const lineStaffed = (item.staffedResources?.length || 0) > 0 || num(item.staffedEffort) > 0
    const rawCostRateStr = String(item.costPerHour ?? '').trim()
    const rawRevRateStr = String(item.revenuePerHour ?? '').trim()
    const parsedDirectCost = rawCostRateStr !== '' && Number.isFinite(Number(rawCostRateStr)) ? Number(rawCostRateStr) : undefined
    const parsedDirectRev = rawRevRateStr !== '' && Number.isFinite(Number(rawRevRateStr)) ? Number(rawRevRateStr) : undefined
    const savedKey = item.sapDeleteKeys?.[0]
    const resType = savedKey?.resType || (type === 'team' ? '0ACT' : type === 'additional' ? '0ADL' : '0EXP')
    const sapKey: GroupedSapDemand['sapKey'] = {
      projectId: String(savedKey?.projectId || projectId).trim(),
      workPackageId: String(savedKey?.workPackageId || workPackageId).trim(),
      workPackageName: String(savedKey?.workPackageName || workPackageName).trim(),
      resType,
      resourceId: String(savedKey?.resourceId || resourceId).trim(),
      workitem: String(savedKey?.workitem ?? workItem).trim(),
      deliveryServiceOrg: String(savedKey?.deliveryServiceOrg ?? deliveryServiceOrg).trim(),
    }

    const existing = groups.get(groupKey)
    if (!existing) {
      const memberIds = new Set<string>()
      const idVal = String(item.resourceDemandId || '').trim()
      if (idVal) memberIds.add(idVal)
      groups.set(groupKey, {
        type,
        resourceId,
        roleName: String(item.roleName || resourceId).trim(),
        deliveryServiceOrg,
        deliveryServiceOrgName: String(item.deliveryServiceOrgName || '').trim(),
        workItem,
        billing,
        effort: lineEffort,
        totalCost: lineCost,
        totalRevenue: lineRev,
        directCostRate: lineEffort > 0 ? parsedDirectCost : undefined,
        directRevRate: lineEffort > 0 ? parsedDirectRev : undefined,
        costCurrency: String(item.costCurrency || item.currency || '').trim(),
        revenueCurrency: String(item.revenueCurrency || item.currency || '').trim(),
        unitOfMeasure: String(item.unitOfMeasure || '').trim(),
        isStaffed: lineStaffed,
        memberIds,
        sapKey,
      })
    } else {
      existing.effort += lineEffort
      existing.totalCost += lineCost
      existing.totalRevenue += lineRev
      if (lineEffort > 0) {
        if (existing.directCostRate === undefined && parsedDirectCost !== undefined) existing.directCostRate = parsedDirectCost
        if (existing.directRevRate === undefined && parsedDirectRev !== undefined) existing.directRevRate = parsedDirectRev
      }
      if (!existing.costCurrency && (item.costCurrency || item.currency)) existing.costCurrency = String(item.costCurrency || item.currency || '').trim()
      if (!existing.revenueCurrency && (item.revenueCurrency || item.currency)) existing.revenueCurrency = String(item.revenueCurrency || item.currency || '').trim()
      if (!existing.unitOfMeasure && item.unitOfMeasure) existing.unitOfMeasure = String(item.unitOfMeasure || '').trim()
      if (lineStaffed) existing.isStaffed = true
      const idVal = String(item.resourceDemandId || '').trim()
      if (idVal) existing.memberIds.add(idVal)
    }
  }

  // Count occurrences of the 7-field SAP OData PATCH key across groups to detect SAP "multiple similar items" collisions
  const sapKeyCounts = new Map<string, number>()
  const keySig = (k: GroupedSapDemand['sapKey']) => JSON.stringify([
    k.projectId.toUpperCase(),
    k.workPackageId.toUpperCase(),
    k.resType.toUpperCase(),
    k.resourceId.toUpperCase(),
    k.workitem.toUpperCase(),
    k.deliveryServiceOrg.toUpperCase(),
  ])
  for (const g of groups.values()) {
    const sig = keySig(g.sapKey)
    sapKeyCounts.set(sig, (sapKeyCounts.get(sig) || 0) + 1)
  }

  const results: GroupedSapDemand[] = []
  for (const g of groups.values()) {
    const sortedIds = [...g.memberIds].sort()
    const fallbackKey = `SAPKEY:${workPackageId}|${g.sapKey.resType}|${g.resourceId}|${g.deliveryServiceOrg}|${g.workItem}|${g.billing}`
    const demandId = sortedIds[0] || fallbackKey
    const memberIds = sortedIds.length ? sortedIds : [fallbackKey]
    const roundedEffort = Math.round(g.effort * 1000) / 1000
    const roundedTotalCost = Math.round(g.totalCost * 100) / 100
    const roundedTotalRev = Math.round(g.totalRevenue * 100) / 100
    const costRate = g.type === 'expense'
      ? roundedTotalCost
      : g.directCostRate !== undefined
        ? Math.round(g.directCostRate * 100) / 100
        : roundedEffort > 0
          ? Math.round((roundedTotalCost / roundedEffort) * 100) / 100
          : roundedTotalCost
    const revenueRate = g.type === 'expense'
      ? roundedTotalRev
      : g.billing === 'Non-Billable'
        ? 0
        : g.directRevRate !== undefined
          ? Math.round(g.directRevRate * 100) / 100
          : roundedEffort > 0
            ? Math.round((roundedTotalRev / roundedEffort) * 100) / 100
            : roundedTotalRev

    results.push({
      demandId,
      memberIds,
      type: g.type,
      demandType: g.type === 'team' ? 'Role' : g.type === 'additional' ? 'Additional Resource' : 'Expense',
      workPackageId,
      workPackageName,
      resourceId: g.resourceId,
      roleName: g.roleName,
      deliveryServiceOrg: g.deliveryServiceOrg,
      deliveryServiceOrgName: g.deliveryServiceOrgName,
      workItem: g.workItem,
      billingControlCategory: g.billing,
      effort: roundedEffort,
      totalCost: roundedTotalCost,
      totalRevenue: roundedTotalRev,
      costRate,
      revenueRate,
      costCurrency: g.costCurrency,
      revenueCurrency: g.revenueCurrency,
      unitOfMeasure: g.unitOfMeasure,
      isStaffed: g.isStaffed,
      hasAmbiguousSapKey: (sapKeyCounts.get(keySig(g.sapKey)) || 0) > 1,
      sapKey: g.sapKey,
    })
  }
  return results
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

function formatDemandWorkPackageLabel(name?: string, id?: string) {
  const cleanName = (name || '').trim()
  const cleanId = (id || '').trim()
  if (cleanName && cleanId) return `${cleanName} (${cleanId})`
  return cleanName || cleanId
}

function buildWorkPackageLabelEntries(workPackages: DemandTemplateWorkPackage[]) {
  const seen = new Set<string>()
  const entries: Array<{ label: string; isService: boolean }> = []
  for (const item of workPackages) {
    const label = formatDemandWorkPackageLabel(item.name, item.id)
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
 * - Disabled / Not Applicable Light White: #F7F7F7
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
    <fill><patternFill patternType="solid"><fgColor rgb="FFF7F7F7"/><bgColor indexed="64"/></patternFill></fill>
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
    <!-- 17: Result Reason / Other Status (locked, light white #F7F7F7) -->
    <xf numFmtId="0" fontId="0" fillId="7" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="1"/></xf>
  </cellXfs>
  <dxfs count="5">
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFEDF7F6"/><bgColor rgb="FFEDF7F6"/></patternFill></fill></dxf>
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFDF8E7"/><bgColor rgb="FFFDF8E7"/></patternFill></fill></dxf>
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFF1EDF8"/><bgColor rgb="FFF1EDF8"/></patternFill></fill></dxf>
    <dxf><font><color rgb="FF6B7280"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFF7F7F7"/><bgColor rgb="FFF7F7F7"/></patternFill></fill></dxf>
    <dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>
  </dxfs>
</styleSheet>`
}

type MasterColumn = {
  header: string
  definedName: string
  values: string[]
  width?: number
}

const UPLOAD_HEADERS: Array<{ label: string; width: number; hidden?: boolean }> = [
  { label: 'Demand Type *', width: 26 },
  { label: 'Work Package', width: 38 },
  { label: 'Resource Type / Additional Resource Type / Expense Type *', width: 44 },
  { label: 'Delivery Organization *', width: 34 },
  { label: 'Work Item', width: 30 },
  { label: 'Effort (Planned)', width: 20 },
  { label: 'Billing Control Category *', width: 28 },
  { label: 'Quantity *', width: 15 },
  { label: 'Cost', width: 16 },
  { label: 'Revenue', width: 16 },
]

const RESULT_EXTRA_HEADERS: Array<{ label: string; width: number; hidden?: boolean }> = [
  { label: 'Status', width: 16 },
  { label: 'Reason', width: 50 },
]

function buildLegendSheetXml(projectId: string, counts: { workPackages: number; serviceWorkPackages: number; roles: number; additional: number; expenses: number; orgs: number; workItems: number }) {
  const colAWidth = 44
  const colBWidth = 44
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
  const subtitle = `One Upload Data sheet is used to review/edit existing SAP demands or add new Role, Additional Resource and Expense records. (Project: ${projectId || 'Current Project'})`
  const footerNote = 'Existing SAP demands are pre-loaded at the top of Upload Data. On existing rows, Demand Type (Col A) and Work Package (Col B) are non-editable (locked); applicable demand fields (Resource/ADL/Expense Type, Delivery Org, Work Item, Effort, Quantity, Cost, and for Resource Based WPs Billing Category & Revenue) are editable. Unchanged existing rows are skipped automatically on upload. Rows where ALL 10 columns (A–J) are identical highlight in RED as duplicates; changing even a single field (such as Quantity or Effort) treats them as distinct rows.'
  const rowsXml = [
    `<row r="1" ht="32" customHeight="1">${inlineCell('A1', 'CUSTOMER PROJECT – DEMAND UPLOAD TEMPLATE', 3)}${inlineCell('B1', '', 3)}${inlineCell('C1', '', 3)}</row>`,
    `<row r="2" ht="${legendRowHeight([[subtitle, colAWidth + colBWidth + colCWidth]], 28)}" customHeight="1">${inlineCell('A2', subtitle, 4)}${inlineCell('B2', '', 4)}${inlineCell('C2', '', 4)}</row>`,
    `<row r="3" ht="14" customHeight="1"/>`,
    `<row r="4" ht="32" customHeight="1">${inlineCell('A4', 'Colour', 5)}${inlineCell('B4', 'Demand Type', 5)}${inlineCell('C4', 'Applicable fields / rules', 5)}</row>`,
    makeRow(5, 'Light Aqua', 'Role', 'A:G and I:J highlighted. Effort (Planned) > 0 in column F is mandatory. Cost (I) and Revenue (J) are optional (enter to save custom rate, or leave blank to fetch from SAP). Quantity (H) is light white and blocked.', 6, 9, 9),
    makeRow(6, 'Light Yellow', 'Additional Resource', 'A:E and G:J highlighted. Quantity (> 0) in column H is mandatory. Cost (I) and Revenue (J) are optional (enter to save custom rate, or leave blank to fetch from SAP). Effort (F) is light white and blocked.', 7, 9, 9),
    makeRow(7, 'Light Lavender', 'Expense', 'A:C, G and I:J highlighted. Cost (> 0) in column I is mandatory; Revenue (>= 0) in column J is optional. Delivery Org (D), Work Item (E), Effort (F) and Quantity (H) are light white and blocked.', 8, 9, 9),
    `<row r="8" ht="14" customHeight="1"/>`,
    `<row r="9" ht="28" customHeight="1">${inlineCell('A9', 'Dropdowns & Parity Rules (Same as Manual Entry)', 5)}${inlineCell('B9', '', 5)}${inlineCell('C9', '', 5)}</row>`,
    makeRow(10, 'Demand Type *', 'Role / Additional Resource / Expense', 'Automatically filters column C dropdown, highlights applicable columns, and grays out & blocks non-applicable columns. Non-editable (locked) on existing rows.', 4, 9, 9),
    makeRow(11, 'Work Package', `${counts.workPackages} Work Package(s) (${counts.serviceWorkPackages} Service Based)`, 'Required for every row. For Service Based work packages, Billing Control Category (Col G) and Revenue (Col J) are disabled (grayed out and blocked — leave blank; only Cost applies to demands). Non-editable (locked) on existing rows.', 4, 9, 9),
    makeRow(12, 'Resource Type / Additional Resource Type / Expense Type *', `${counts.roles} Roles · ${counts.additional} Additional Resources · ${counts.expenses} Expenses`, 'Cascades automatically based on selected Demand Type in column A. Editable on both existing and new rows.', 4, 9, 9),
    makeRow(13, 'Delivery Organization *', `${counts.orgs} Delivery Organizations`, 'Required for Role and Additional Resource only. Blocked and grayed out for Expense. Editable on Role and Additional Resource rows.', 4, 9, 9),
    makeRow(14, 'Work Item', `${counts.workItems} Work Item(s)`, 'Optional for Role and Additional Resource only. Blocked and grayed out for Expense. Editable on Role and Additional Resource rows.', 4, 9, 9),
    makeRow(15, 'Billing Control Category *', 'Billable / Non-Billable (Resource Based only)', 'Mandatory for Resource Based work packages. Automatically disabled (grayed out and blocked) along with Revenue (Col J) for Service Based work packages.', 4, 9, 9),
    `<row r="16" ht="14" customHeight="1"/>`,
    `<row r="17" ht="${legendRowHeight([['Editing & Results', colAWidth], [footerNote, colBWidth + colCWidth]], 38)}" customHeight="1">${inlineCell('A17', 'Editing & Results', 13)}${inlineCell('B17', footerNote, 13)}${inlineCell('C17', '', 13)}</row>`,
  ]

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  <dimension ref="A1:C17"/>
  <sheetViews><sheetView showGridLines="0" workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="15"/>
  <cols>
    <col min="1" max="1" width="${colAWidth}" customWidth="1"/>
    <col min="2" max="2" width="${colBWidth}" customWidth="1"/>
    <col min="3" max="3" width="${colCWidth}" customWidth="1"/>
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

function buildUploadDataSheetXml(
  resultRows?: DemandResultExportRow[],
  existingDemands?: DemandTemplateExistingRow[],
  workPackageLabelById?: Map<string, string>,
  projectStage?: string,
  serviceWorkPackageIds?: Set<string>,
) {
  const includeResults = Array.isArray(resultRows)
  const headers = includeResults ? [...UPLOAD_HEADERS, ...RESULT_EXTRA_HEADERS] : [...UPLOAD_HEADERS]
  const lastColLetter = columnLetter(headers.length - 1)
  const existingRows = !includeResults && existingDemands?.length ? existingDemands : []
  const populatedCount = includeResults ? (resultRows?.length || 0) : existingRows.length
  const newStartRow = includeResults ? 2 : populatedCount + 2
  const lastRow = Math.max(MAX_INPUT_ROWS + 1, populatedCount + 100)
  const normalizedStage = String(projectStage || '').trim()
  const isClosedOrCompleted = /completed|closed|p004|p005/i.test(normalizedStage)

  const existingRowCellStyles = (params: {
    type: 'team' | 'additional' | 'expense'
    isServiceWorkPackage?: boolean
  }) => {
    const locked = 14
    if (isClosedOrCompleted) {
      return { a: locked, b: locked, c: locked, d: locked, e: locked, f: locked, g: locked, h: locked, i: locked, j: locked }
    }
    const active = params.type === 'team' ? 10 : params.type === 'additional' ? 11 : 12
    const isServiceWp = Boolean(params.isServiceWorkPackage)
    if (params.type === 'team') {
      return {
        a: locked,
        b: locked,
        c: active,
        d: active,
        e: active,
        f: active,
        g: isServiceWp ? locked : active,
        h: locked,
        i: active,
        j: isServiceWp ? locked : active,
      }
    }
    if (params.type === 'additional') {
      return {
        a: locked,
        b: locked,
        c: active,
        d: active,
        e: active,
        f: locked,
        g: isServiceWp ? locked : active,
        h: active,
        i: active,
        j: isServiceWp ? locked : active,
      }
    }
    return {
      a: locked,
      b: locked,
      c: active,
      d: locked,
      e: locked,
      f: locked,
      g: isServiceWp ? locked : active,
      h: locked,
      i: active,
      j: isServiceWp ? locked : active,
    }
  }

  const colTags = headers
    .map((header, index) => `<col min="${index + 1}" max="${index + 1}" width="${header.width}" customWidth="1"/>`)
    .join('')

  const headerCells = headers
    .map((header, index) => inlineCell(`${columnLetter(index)}1`, header.label, 1))
    .join('')

  const rowsXml: string[] = [`<row r="1" ht="43.9" customHeight="1">${headerCells}</row>`]
  const resultEditableNewRows: number[] = []

  if (resultRows && resultRows.length) {
    resultRows.forEach((row, index) => {
      const r = index + 2
      const normStatus = (row.status || '').trim().toLowerCase()
      const isCompleted = normStatus === 'success' || normStatus === 'updated' || normStatus === 'unchanged'
      const isExistingRow = row.action === 'update' || Boolean(row.demandId?.trim())
      if (!isCompleted && !isExistingRow) resultEditableNewRows.push(r)
      const statusStyle = isCompleted ? 15 : normStatus === 'failed' ? 16 : 17
      const demandTypeDisplay = row.demandType || (row.type === 'team' ? 'Role' : row.type === 'additional' ? 'Additional Resource' : 'Expense')
      const wpKey = (row.workPackageId || '').trim().toUpperCase()
      const isServiceWp = Boolean(serviceWorkPackageIds?.has(wpKey))
      const workPackageDisplay = workPackageLabelById?.get(wpKey) || formatDemandWorkPackageLabel(row.workPackageName, row.workPackageId)
      const resourceDisplay = row.resourceName || row.resourceId || ''
      const deliveryOrgDisplay = row.type === 'expense' ? '' : (row.deliveryServiceOrgName || row.deliveryServiceOrg || '')
      const workItemDisplay = row.type === 'expense' ? '' : (row.workItemName || row.workItem || '')
      const costDisplay = row.expenseCost || ''
      const billingDisplay = isServiceWp && isCompleted ? '' : (row.billingControlCategory || '')
      const revenueDisplay = isServiceWp && isCompleted ? '' : (row.expenseRevenue || '')

      let styles: { a: number; b: number; c: number; d: number; e: number; f: number; g: number; h: number; i: number; j: number }
      if (isCompleted) {
        styles = { a: 14, b: 14, c: 14, d: 14, e: 14, f: 14, g: 14, h: 14, i: 14, j: 14 }
      } else if (isExistingRow) {
        styles = existingRowCellStyles({
          type: row.type,
          isServiceWorkPackage: isServiceWp,
        })
      } else {
        const activeStyle = row.type === 'team' ? 10 : row.type === 'additional' ? 11 : 12
        const inactiveStyle = 2
        styles = {
          a: activeStyle,
          b: activeStyle,
          c: activeStyle,
          d: row.type === 'expense' ? inactiveStyle : activeStyle,
          e: row.type === 'expense' ? inactiveStyle : activeStyle,
          f: row.type === 'team' ? activeStyle : inactiveStyle,
          g: isServiceWp ? 14 : activeStyle,
          h: row.type === 'additional' ? activeStyle : inactiveStyle,
          i: activeStyle,
          j: isServiceWp ? 14 : activeStyle,
        }
      }

      const cells = [
        inlineCell(`A${r}`, demandTypeDisplay, styles.a),
        inlineCell(`B${r}`, workPackageDisplay, styles.b),
        inlineCell(`C${r}`, resourceDisplay, styles.c),
        inlineCell(`D${r}`, deliveryOrgDisplay, styles.d),
        inlineCell(`E${r}`, workItemDisplay, styles.e),
        numericOrInlineCell(`F${r}`, row.type === 'team' ? row.plannedEffort : '', styles.f),
        inlineCell(`G${r}`, billingDisplay, styles.g),
        numericOrInlineCell(`H${r}`, row.type === 'additional' ? row.quantity : '', styles.h),
        numericOrInlineCell(`I${r}`, costDisplay, styles.i),
        numericOrInlineCell(`J${r}`, revenueDisplay, styles.j),
        inlineCell(`K${r}`, row.status || '', statusStyle),
        inlineCell(`L${r}`, row.reason || '', 17),
      ]
      rowsXml.push(`<row r="${r}" ht="22" customHeight="1">${cells.join('')}</row>`)
    })
  } else if (existingRows.length) {
    existingRows.forEach((row, index) => {
      const r = index + 2
      const wpKey = row.workPackageId.trim().toUpperCase()
      const isServiceWp = Boolean(serviceWorkPackageIds?.has(wpKey))
      const wpDisplay = workPackageLabelById?.get(wpKey) || formatDemandWorkPackageLabel(row.workPackageName, row.workPackageId)
      const resourceDisplay = row.resourceName || row.resourceId || ''
      const deliveryOrgDisplay = row.type === 'expense' ? '' : (row.deliveryServiceOrgName || row.deliveryServiceOrg || '')
      const workItemDisplay = row.type === 'expense' ? '' : (row.workItemName || row.workItem || '')
      const styles = existingRowCellStyles({
        type: row.type,
        isServiceWorkPackage: isServiceWp,
      })
      const cells = [
        inlineCell(`A${r}`, row.demandType, styles.a),
        inlineCell(`B${r}`, wpDisplay, styles.b),
        inlineCell(`C${r}`, resourceDisplay, styles.c),
        inlineCell(`D${r}`, deliveryOrgDisplay, styles.d),
        inlineCell(`E${r}`, workItemDisplay, styles.e),
        numericOrInlineCell(`F${r}`, row.type === 'team' ? (row.plannedEffort || '') : '', styles.f),
        inlineCell(`G${r}`, isServiceWp ? '' : (row.billingControlCategory || ''), styles.g),
        numericOrInlineCell(`H${r}`, row.type === 'additional' ? (row.quantity || '') : '', styles.h),
        numericOrInlineCell(`I${r}`, row.expenseCost || '', styles.i),
        numericOrInlineCell(`J${r}`, isServiceWp ? '' : (row.expenseRevenue || ''), styles.j),
      ]
      rowsXml.push(`<row r="${r}" ht="22" customHeight="1">${cells.join('')}</row>`)
    })
  }

  for (let rowNumber = populatedCount + 2; rowNumber <= lastRow; rowNumber += 1) {
    const cells = headers
      .map((_, colIndex) => {
        const style = colIndex >= UPLOAD_HEADERS.length ? 17 : 2
        return `<c r="${columnLetter(colIndex)}${rowNumber}" s="${style}"/>`
      })
      .join('')
    rowsXml.push(`<row r="${rowNumber}" ht="22" customHeight="1">${cells}</row>`)
  }

  const validationEndRow = Math.max(VALIDATION_LAST_ROW, lastRow)
  const serviceWpGraySqref = `G${newStartRow}:G${validationEndRow} J${newStartRow}:J${validationEndRow}`
  const roleCfSqref = `A${newStartRow}:G${validationEndRow} I${newStartRow}:J${validationEndRow}`
  const roleGraySqref = `H${newStartRow}:H${validationEndRow}`
  const additionalCfSqref = `A${newStartRow}:E${validationEndRow} G${newStartRow}:J${validationEndRow}`
  const additionalGraySqref = `F${newStartRow}:F${validationEndRow}`
  const expenseCfSqref = `A${newStartRow}:C${validationEndRow} G${newStartRow}:G${validationEndRow} I${newStartRow}:J${validationEndRow}`
  const expenseGraySqref = `D${newStartRow}:F${validationEndRow} H${newStartRow}:H${validationEndRow}`

  const dupRangeExpr = `($A$2:$A$${validationEndRow}&amp;"^"&amp;$B$2:$B$${validationEndRow}&amp;"^"&amp;$C$2:$C$${validationEndRow}&amp;"^"&amp;$D$2:$D$${validationEndRow}&amp;"^"&amp;$E$2:$E$${validationEndRow}&amp;"^"&amp;$F$2:$F$${validationEndRow}&amp;"^"&amp;$G$2:$G$${validationEndRow}&amp;"^"&amp;$H$2:$H$${validationEndRow}&amp;"^"&amp;$I$2:$I$${validationEndRow}&amp;"^"&amp;$J$2:$J$${validationEndRow})`
  const dupRowExpr = `($A2&amp;"^"&amp;$B2&amp;"^"&amp;$C2&amp;"^"&amp;$D2&amp;"^"&amp;$E2&amp;"^"&amp;$F2&amp;"^"&amp;$G2&amp;"^"&amp;$H2&amp;"^"&amp;$I2&amp;"^"&amp;$J2)`
  const duplicateCfCondition = includeResults
    ? `AND($K2&lt;&gt;"Success",$K2&lt;&gt;"Updated",$K2&lt;&gt;"Unchanged",$A2&lt;&gt;"",$B2&lt;&gt;"",$C2&lt;&gt;"",SUMPRODUCT(--(${dupRangeExpr}=${dupRowExpr}))&gt;1)`
    : `AND($A2&lt;&gt;"",$B2&lt;&gt;"",$C2&lt;&gt;"",SUMPRODUCT(--(${dupRangeExpr}=${dupRowExpr}))&gt;1)`

  // For Result workbooks, apply dynamic row coloring ONLY to failed/blank rows (not completed in $K)
  const serviceWpCfCondition = includeResults
    ? `AND($K${newStartRow}&lt;&gt;"Success",$K${newStartRow}&lt;&gt;"Updated",$K${newStartRow}&lt;&gt;"Unchanged",$B${newStartRow}&lt;&gt;"",COUNTIF(WP_Service_List,$B${newStartRow})&gt;0)`
    : `AND($B${newStartRow}&lt;&gt;"",COUNTIF(WP_Service_List,$B${newStartRow})&gt;0)`
  const cfCondition = (typeLabel: string) => includeResults
    ? `AND($K${newStartRow}&lt;&gt;"Success",$K${newStartRow}&lt;&gt;"Updated",$K${newStartRow}&lt;&gt;"Unchanged",$A${newStartRow}="${typeLabel}")`
    : `$A${newStartRow}="${typeLabel}"`

  const blankStartAfterResults = populatedCount + 2
  const abSqrefA = includeResults
    ? [...resultEditableNewRows.map(r => `A${r}`), ...(blankStartAfterResults <= validationEndRow ? [`A${blankStartAfterResults}:A${validationEndRow}`] : [])].join(' ')
    : `A${newStartRow}:A${validationEndRow}`
  const abSqrefB = includeResults
    ? [...resultEditableNewRows.map(r => `B${r}`), ...(blankStartAfterResults <= validationEndRow ? [`B${blankStartAfterResults}:B${validationEndRow}`] : [])].join(' ')
    : `B${newStartRow}:B${validationEndRow}`

  const validations: string[] = []
  if (abSqrefA) {
    validations.push(`<dataValidation type="list" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Invalid selection" error="Please select Role, Additional Resource, or Expense from the dropdown." sqref="${abSqrefA}"><formula1>DemandType_List</formula1></dataValidation>`)
  }
  if (abSqrefB) {
    validations.push(`<dataValidation type="list" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Invalid Work Package" error="Select a valid Work Package from the dropdown." sqref="${abSqrefB}"><formula1>WP_List</formula1></dataValidation>`)
  }
  validations.push(
    `<dataValidation type="list" errorStyle="warning" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Check selection" error="Select a matching value from the dropdown." sqref="C2:C${validationEndRow}"><formula1>IF($A2="Role",DT_Role,IF($A2="Additional Resource",DT_Additional_Resource,IF($A2="Expense",DT_Expense,DT_All)))</formula1></dataValidation>`,
    `<dataValidation type="list" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Delivery Org Not Allowed" error="Delivery Organization is allowed ONLY for Role and Additional Resource rows. Leave blank for Expense." sqref="D2:D${validationEndRow}"><formula1>IF(OR($A2="Role",$A2="Additional Resource"),BU_All,DT_Empty)</formula1></dataValidation>`,
    `<dataValidation type="list" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Work Item Not Allowed / Invalid" error="Work Item is allowed ONLY for Role and Additional Resource rows. Leave blank for Expense." sqref="E2:E${validationEndRow}"><formula1>IF(OR($A2="Role",$A2="Additional Resource"),WorkItem_List,DT_Empty)</formula1></dataValidation>`,
    `<dataValidation type="custom" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Effort Not Allowed / Invalid" error="Effort (Planned) is allowed ONLY for Role rows (must be &gt; 0). Leave blank for Additional Resource and Expense." sqref="F2:F${validationEndRow}"><formula1>AND($A2="Role",ISNUMBER(F2),F2&gt;0)</formula1></dataValidation>`,
    `<dataValidation type="list" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Billing Category Not Allowed / Invalid" error="Billing Control Category is disabled for Service Based work packages (leave blank). For Resource Based work packages, select Billable or Non-Billable." sqref="G2:G${validationEndRow}"><formula1>IF(AND($B2&lt;&gt;"",COUNTIF(WP_Service_List,$B2)&gt;0),DT_Empty,Billing_List)</formula1></dataValidation>`,
    `<dataValidation type="custom" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Quantity Not Allowed / Invalid" error="Quantity is allowed ONLY for Additional Resource rows (must be &gt; 0). Leave blank for Role and Expense." sqref="H2:H${validationEndRow}"><formula1>AND($A2="Additional Resource",ISNUMBER(H2),H2&gt;0)</formula1></dataValidation>`,
    `<dataValidation type="custom" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Invalid Cost" error="Expense Cost must be greater than 0. For Role / Additional Resource, Cost must be 0 or greater (or leave blank to fetch from SAP)." sqref="I2:I${validationEndRow}"><formula1>IF($A2="Expense",AND(ISNUMBER(I2),I2&gt;0),AND(ISNUMBER(I2),I2&gt;=0))</formula1></dataValidation>`,
    `<dataValidation type="custom" errorStyle="stop" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorTitle="Revenue Not Allowed / Invalid" error="Revenue is disabled for Service Based work packages (leave blank). For Resource Based work packages, enter 0 or greater (or leave blank to fetch from SAP)." sqref="J2:J${validationEndRow}"><formula1>AND(NOT(AND($B2&lt;&gt;"",COUNTIF(WP_Service_List,$B2)&gt;0)),ISNUMBER(J2),J2&gt;=0)</formula1></dataValidation>`,
  )

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  <dimension ref="A1:${lastColLetter}${lastRow}"/>
  <sheetViews><sheetView showGridLines="0" tabSelected="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="${existingRows.length ? 'C2' : `A${newStartRow}`}" sqref="${existingRows.length ? 'C2' : `A${newStartRow}`}"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="22"/>
  <cols>${colTags}</cols>
  <sheetData>${rowsXml.join('')}</sheetData>
  <sheetProtection sheet="1" objects="1" scenarios="1" formatColumns="0" formatRows="0" sort="0" autoFilter="0"/>
  <autoFilter ref="A1:${lastColLetter}${lastRow}"/>
  <conditionalFormatting sqref="A2:J${validationEndRow}">
    <cfRule type="expression" dxfId="4" priority="1" stopIfTrue="1"><formula>${duplicateCfCondition}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="${serviceWpGraySqref}">
    <cfRule type="expression" dxfId="3" priority="2" stopIfTrue="1"><formula>${serviceWpCfCondition}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="${roleCfSqref}">
    <cfRule type="expression" dxfId="0" priority="3" stopIfTrue="1"><formula>${cfCondition('Role')}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="${roleGraySqref}">
    <cfRule type="expression" dxfId="3" priority="4" stopIfTrue="1"><formula>${cfCondition('Role')}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="${additionalCfSqref}">
    <cfRule type="expression" dxfId="1" priority="5" stopIfTrue="1"><formula>${cfCondition('Additional Resource')}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="${additionalGraySqref}">
    <cfRule type="expression" dxfId="3" priority="6" stopIfTrue="1"><formula>${cfCondition('Additional Resource')}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="${expenseCfSqref}">
    <cfRule type="expression" dxfId="2" priority="7" stopIfTrue="1"><formula>${cfCondition('Expense')}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="${expenseGraySqref}">
    <cfRule type="expression" dxfId="3" priority="8" stopIfTrue="1"><formula>${cfCondition('Expense')}</formula></cfRule>
  </conditionalFormatting>
  <dataValidations count="${validations.length}">${validations.join('')}</dataValidations>
  <pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
  <pageSetup orientation="landscape"/>
</worksheet>`
}

function buildSampleDataSheetXml(samples: {
  workPackage: string
  isServiceWorkPackage?: boolean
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

  const isSvc = Boolean(samples.isServiceWorkPackage)
  const rowsXml = [
    `<row r="1" ht="43.9" customHeight="1">${headerCells}</row>`,
    `<row r="2" ht="22" customHeight="1">${[
      inlineCell('A2', 'Role', 10),
      inlineCell('B2', samples.workPackage, 10),
      inlineCell('C2', samples.teamRole, 10),
      inlineCell('D2', samples.deliveryOrg, 10),
      inlineCell('E2', samples.workItem, 10),
      numberCell('F2', 100, 10),
      inlineCell('G2', isSvc ? '' : samples.sampleBillingCategory, isSvc ? 14 : 10),
      inlineCell('H2', '', 14),
      inlineCell('I2', '', 10),
      inlineCell('J2', '', isSvc ? 14 : 10),
    ].join('')}</row>`,
    `<row r="3" ht="22" customHeight="1">${[
      inlineCell('A3', 'Additional Resource', 11),
      inlineCell('B3', samples.workPackage, 11),
      inlineCell('C3', samples.additionalResource, 11),
      inlineCell('D3', samples.deliveryOrg, 11),
      inlineCell('E3', samples.workItem, 11),
      inlineCell('F3', '', 14),
      inlineCell('G3', isSvc ? '' : samples.sampleBillingCategory, isSvc ? 14 : 11),
      numberCell('H3', 1, 11),
      inlineCell('I3', '', 11),
      inlineCell('J3', '', isSvc ? 14 : 11),
    ].join('')}</row>`,
    `<row r="4" ht="22" customHeight="1">${[
      inlineCell('A4', 'Expense', 12),
      inlineCell('B4', samples.workPackage, 12),
      inlineCell('C4', samples.expenseType, 12),
      inlineCell('D4', '', 14),
      inlineCell('E4', '', 14),
      inlineCell('F4', '', 14),
      inlineCell('G4', isSvc ? '' : samples.sampleBillingCategory, isSvc ? 14 : 12),
      inlineCell('H4', '', 14),
      numberCell('I4', 1000, 12),
      isSvc ? inlineCell('J4', '', 14) : numberCell('J4', 1200, 12),
    ].join('')}</row>`,
  ]

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  <dimension ref="A1:J4"/>
  <sheetViews><sheetView showGridLines="0" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="22"/>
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
    <sheet name="_Lists" sheetId="4" state="hidden" r:id="rId4"/>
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
    { header: 'Work Packages', definedName: 'WP_List', values: workPackageValues.length ? workPackageValues : ['Enter Work Package'], width: 40 },
    { header: 'Service Work Packages', definedName: 'WP_Service_List', values: serviceWorkPackageValues.length ? serviceWorkPackageValues : ['__NO_SERVICE_WP__'], width: 40 },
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

  const workPackageLabelById = new Map<string, string>()
  const serviceWorkPackageIds = new Set<string>()
  for (const item of workPackages) {
    const id = (item.id || '').trim()
    if (!id) continue
    const label = formatDemandWorkPackageLabel(item.name, id)
    const idUpper = id.toUpperCase()
    workPackageLabelById.set(idUpper, label)
    const normalizedType = String(item.type || '').trim().toLowerCase()
    if (normalizedType === 'service' || normalizedType === 'u') {
      serviceWorkPackageIds.add(idUpper)
    }
  }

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
    'xl/worksheets/sheet2.xml': encoder.encode(buildUploadDataSheetXml(resultRows, input.existingDemands, workPackageLabelById, input.projectStage, serviceWorkPackageIds)),
    'xl/worksheets/sheet3.xml': encoder.encode(buildSampleDataSheetXml({
      workPackage: sampleWpEntry?.label || '',
      isServiceWorkPackage: Boolean(sampleWpEntry?.isService),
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

export type DemandProjectStageFlags = {
  isClosedOrCompleted: boolean
  isExecution: boolean
}

export function classifyDemandProjectStage(projectStage?: string): DemandProjectStageFlags {
  const stageText = String(projectStage || '').trim()
  const lower = stageText.toLowerCase()
  const upper = stageText.toUpperCase()
  return {
    isClosedOrCompleted: lower.includes('completed') || lower.includes('closed') || upper === 'P004' || upper === 'P005',
    isExecution: lower.includes('execution') || upper === 'P003',
  }
}

export function buildDemandLiveLookup(groupedDemands: GroupedSapDemand[]): Map<string, GroupedSapDemand> {
  const map = new Map<string, GroupedSapDemand>()
  for (const demand of groupedDemands) {
    if (demand.demandId) map.set(demand.demandId.trim().toUpperCase(), demand)
    for (const memberId of demand.memberIds) {
      const key = String(memberId || '').trim().toUpperCase()
      if (key) map.set(key, demand)
    }
  }
  return map
}

export type DemandRowComparisonInput = {
  demandId: string
  type: 'team' | 'additional' | 'expense'
  validDemandType: boolean
  workPackageId: string
  isServiceWorkPackage?: boolean
  resourceId: string
  resourceName: string
  deliveryServiceOrg: string
  deliveryServiceOrgName: string
  workItem: string
  workItemName: string
  billingControlCategory: string
  rawPlannedEffort: string
  rawQuantity: string
  rawExpenseCost: string
  rawExpenseRevenue: string
  resolveResourceLabel?: (code: string, type: 'team' | 'additional' | 'expense') => string
  resolveOrgLabel?: (code: string) => string
  resolveWorkItemLabel?: (code: string, wpId: string) => string
}

export type DemandRowComparisonResult = {
  matchedLive?: GroupedSapDemand
  action: 'create' | 'update' | 'unchanged'
  guardErrors: string[]
  changeSummary: string[]
  costRateChanged: boolean
  revenueRateChanged: boolean
  needsLiveCostLookup: boolean
  needsLiveRevenueLookup: boolean
  effectiveCost: string
  effectiveRevenue: string
  changedFieldKeys: Array<'resourceId' | 'deliveryServiceOrg' | 'workitem' | 'effort' | 'billingControlCategory' | 'expenseCost' | 'expenseRevenue'>
}

/**
 * Compares a single uploaded Demand row directly against live SAP data using Demand ID (Zero-Snapshot).
 * Enforces all safety guards: unknown Demand ID block, immutable Demand Type / Work Package,
 * ambiguous SAP key block, Completed/Closed stage lock, Staffed Role core locks, and In Execution locks.
 */
export function evaluateDemandAgainstLiveSap(
  row: DemandRowComparisonInput,
  liveByDemandId: Map<string, GroupedSapDemand>,
  projectStage?: string,
): DemandRowComparisonResult {
  const cleanDemandId = row.demandId.trim()
  const isServiceWp = Boolean(row.isServiceWorkPackage)
  if (!cleanDemandId) {
    const isNonBill = row.billingControlCategory.trim().toLowerCase().includes('non')
    return {
      action: 'create',
      guardErrors: [],
      changeSummary: [],
      costRateChanged: false,
      revenueRateChanged: false,
      needsLiveCostLookup: (row.type === 'team' || row.type === 'additional') && row.rawExpenseCost === '',
      needsLiveRevenueLookup: !isServiceWp && (row.type === 'team' || row.type === 'additional') && !isNonBill && row.rawExpenseRevenue === '',
      effectiveCost: row.rawExpenseCost,
      effectiveRevenue: isServiceWp ? row.rawExpenseRevenue : (row.type === 'expense' ? row.rawExpenseRevenue : (row.rawExpenseRevenue || (isNonBill ? '0' : ''))),
      changedFieldKeys: [],
    }
  }

  const live = liveByDemandId.get(cleanDemandId.toUpperCase())
  if (!live) {
    return {
      action: 'update',
      guardErrors: ['Demand ID not found in SAP (deleted or wrong project)'],
      changeSummary: [],
      costRateChanged: false,
      revenueRateChanged: false,
      needsLiveCostLookup: false,
      needsLiveRevenueLookup: false,
      effectiveCost: row.rawExpenseCost,
      effectiveRevenue: row.rawExpenseRevenue,
      changedFieldKeys: [],
    }
  }

  const { isClosedOrCompleted, isExecution } = classifyDemandProjectStage(projectStage)
  const guardErrors: string[] = []
  const changeSummary: string[] = []
  const changedFieldKeys: DemandRowComparisonResult['changedFieldKeys'] = []
  const num = (v: string) => {
    const n = Number(v)
    return Number.isFinite(n) ? n : 0
  }
  const eqNum = (a: number, b: number, tol = 0.01) => Math.abs(a - b) <= tol

  // Immutable identity checks
  if (!row.validDemandType || row.type !== live.type) {
    guardErrors.push(`Cannot change Demand Type on existing demand (${live.demandType})`)
  }
  if (row.workPackageId.trim().toUpperCase() !== live.workPackageId.trim().toUpperCase()) {
    guardErrors.push(`Cannot move existing demand to another Work Package (${live.workPackageId})`)
  }

  // If Demand Type or WP itself was tampered, do not compute misleading field diffs
  if (guardErrors.length) {
    return {
      matchedLive: live,
      action: 'update',
      guardErrors,
      changeSummary: [],
      costRateChanged: false,
      revenueRateChanged: false,
      needsLiveCostLookup: false,
      needsLiveRevenueLookup: false,
      effectiveCost: row.rawExpenseCost || String(live.type === 'expense' ? live.totalCost : live.costRate),
      effectiveRevenue: row.rawExpenseRevenue || String(live.type === 'expense' ? live.totalRevenue : live.revenueRate),
      changedFieldKeys: [],
    }
  }

  const liveResLabel = row.resolveResourceLabel?.(live.resourceId, live.type) || live.roleName || live.resourceId
  const newResLabel = row.resourceName || row.resourceId
  const liveOrgLabel = live.deliveryServiceOrg ? (row.resolveOrgLabel?.(live.deliveryServiceOrg) || live.deliveryServiceOrgName || live.deliveryServiceOrg) : ''
  const newOrgLabel = row.deliveryServiceOrgName || row.deliveryServiceOrg
  const liveWiLabel = live.workItem ? (row.resolveWorkItemLabel?.(live.workItem, live.workPackageId) || live.workItem) : 'Unassigned'
  const newWiLabel = row.workItem ? (row.workItemName || row.workItem) : 'Unassigned'

  const targetBilling: 'Billable' | 'Non-Billable' = isServiceWp
    ? live.billingControlCategory
    : row.billingControlCategory.trim().toLowerCase().includes('non')
      ? 'Non-Billable'
      : 'Billable'

  const resourceChanged = row.resourceId.trim().toUpperCase() !== live.resourceId.trim().toUpperCase()
  const orgChanged = (live.type === 'team' || live.type === 'additional') &&
    row.deliveryServiceOrg.trim().toUpperCase() !== live.deliveryServiceOrg.trim().toUpperCase()
  const workItemChanged = (live.type === 'team' || live.type === 'additional') &&
    row.workItem.trim().toUpperCase() !== live.workItem.trim().toUpperCase()
  const billingChanged = !isServiceWp && targetBilling !== live.billingControlCategory

  const rawEffortStr = live.type === 'team' ? row.rawPlannedEffort : live.type === 'additional' ? row.rawQuantity : ''
  const targetEffortNum = rawEffortStr !== '' ? num(rawEffortStr) : live.effort
  const effortChanged = (live.type === 'team' || live.type === 'additional') &&
    rawEffortStr !== '' &&
    !eqNum(targetEffortNum, live.effort, live.type === 'additional' ? 0.0005 : 0.005)

  // Cost & Revenue comparison
  let costRateChanged = false
  let revenueRateChanged = false
  let expenseCostChanged = false
  let expenseRevenueChanged = false
  let needsLiveCostLookup = false
  let needsLiveRevenueLookup = false
  let effectiveCost: string
  let effectiveRevenue: string

  if (live.type === 'expense') {
    const newCost = row.rawExpenseCost !== '' ? num(row.rawExpenseCost) : live.totalCost
    effectiveCost = row.rawExpenseCost !== '' ? row.rawExpenseCost : String(live.totalCost)
    if (row.rawExpenseCost !== '' && !eqNum(newCost, live.totalCost, 0.01)) {
      expenseCostChanged = true
    }
    if (isServiceWp) {
      effectiveRevenue = row.rawExpenseRevenue
      expenseRevenueChanged = false
    } else {
      const newRev = row.rawExpenseRevenue !== '' ? num(row.rawExpenseRevenue) : 0
      effectiveRevenue = row.rawExpenseRevenue !== '' ? row.rawExpenseRevenue : (live.totalRevenue > 0.01 ? '0' : '')
      if (row.rawExpenseRevenue !== '' && !eqNum(newRev, live.totalRevenue, 0.01)) {
        expenseRevenueChanged = true
      } else if (row.rawExpenseRevenue === '' && live.totalRevenue > 0.01) {
        expenseRevenueChanged = true
      }
    }
  } else {
    // Role / Additional Resource: Excel Col I / Col J hold per-unit Cost Rate & Revenue Rate
    if (row.rawExpenseCost !== '') {
      const enteredCostRate = num(row.rawExpenseCost)
      if (!eqNum(enteredCostRate, live.costRate, 0.01)) {
        costRateChanged = true
        effectiveCost = row.rawExpenseCost
      } else if (resourceChanged || orgChanged) {
        // User changed Role/Delivery Org and left the old Role's cost rate untouched — fetch the new Role/Org live SAP rate
        needsLiveCostLookup = true
        effectiveCost = ''
      } else {
        effectiveCost = row.rawExpenseCost
      }
    } else if (resourceChanged || orgChanged) {
      needsLiveCostLookup = true
      effectiveCost = ''
    } else {
      effectiveCost = String(live.costRate)
    }

    if (isServiceWp) {
      effectiveRevenue = row.rawExpenseRevenue
      revenueRateChanged = false
      needsLiveRevenueLookup = false
    } else if (targetBilling === 'Non-Billable') {
      effectiveRevenue = '0'
      revenueRateChanged = false
    } else if (row.rawExpenseRevenue !== '') {
      const enteredRevRate = num(row.rawExpenseRevenue)
      if (billingChanged && enteredRevRate === 0) {
        // Switched Non-Billable -> Billable while Col J still holds old "0": fetch live SAP Billable revenue rate
        needsLiveRevenueLookup = true
        effectiveRevenue = ''
      } else if (!eqNum(enteredRevRate, live.revenueRate, 0.01) || (billingChanged && enteredRevRate > 0)) {
        revenueRateChanged = true
        effectiveRevenue = row.rawExpenseRevenue
      } else if (resourceChanged || orgChanged) {
        // User changed Role/Delivery Org and left the old Role's revenue rate untouched — fetch the new Role/Org live SAP rate
        needsLiveRevenueLookup = true
        effectiveRevenue = ''
      } else {
        effectiveRevenue = row.rawExpenseRevenue
      }
    } else if (resourceChanged || orgChanged || billingChanged) {
      needsLiveRevenueLookup = true
      effectiveRevenue = ''
    } else {
      effectiveRevenue = String(live.revenueRate)
    }
  }

  const anyChange = resourceChanged || orgChanged || workItemChanged || billingChanged || effortChanged || costRateChanged || revenueRateChanged || expenseCostChanged || expenseRevenueChanged

  if (!anyChange) {
    return {
      matchedLive: live,
      action: 'unchanged',
      guardErrors: [],
      changeSummary: [],
      costRateChanged: false,
      revenueRateChanged: false,
      needsLiveCostLookup: false,
      needsLiveRevenueLookup: false,
      effectiveCost,
      effectiveRevenue,
      changedFieldKeys: [],
    }
  }

  // Stage, Staffing, and Ambiguous SAP Key guards (only triggered if user actually tried to edit this row)
  if (isClosedOrCompleted) {
    guardErrors.push('Project is Completed/Closed — existing demands cannot be updated')
  }
  if (live.hasAmbiguousSapKey) {
    guardErrors.push('Duplicate SAP demand key in this Work Package — update manually in SAP')
  }
  if (live.type === 'team' && live.isStaffed) {
    if (resourceChanged) guardErrors.push('Cannot change Role on a staffed demand')
    if (orgChanged) guardErrors.push('Cannot change Delivery Organization on a staffed demand')
    if (billingChanged) guardErrors.push('Cannot change Billing Category on a staffed demand')
  }
  if (isExecution) {
    if (live.type === 'team') {
      if (resourceChanged) guardErrors.push('Cannot change Role in Execution stage')
      if (orgChanged) guardErrors.push('Cannot change Delivery Organization in Execution stage')
      if (workItemChanged) guardErrors.push('Cannot change Work Item on Role in Execution stage')
      if (billingChanged) guardErrors.push('Cannot change Billing Category in Execution stage')
    } else if (live.type === 'additional') {
      if (resourceChanged) guardErrors.push('Cannot change Additional Resource Type in Execution stage')
      if (orgChanged) guardErrors.push('Cannot change Delivery Organization in Execution stage')
      if (billingChanged) guardErrors.push('Cannot change Billing Category in Execution stage')
    } else if (live.type === 'expense') {
      if (billingChanged) guardErrors.push('Cannot change Billing Category in Execution stage')
    }
  }

  // Build readable Old → New preview summary & changed PATCH field keys
  if (resourceChanged) {
    const label = live.type === 'team' ? 'Role' : live.type === 'additional' ? 'Resource' : 'Expense'
    changeSummary.push(`${label}: ${liveResLabel} → ${newResLabel}`)
    changedFieldKeys.push('resourceId')
  }
  if (orgChanged) {
    changeSummary.push(`Delivery Org: ${liveOrgLabel || '—'} → ${newOrgLabel || '—'}`)
    changedFieldKeys.push('deliveryServiceOrg')
  }
  if (workItemChanged) {
    changeSummary.push(`Work Item: ${liveWiLabel} → ${newWiLabel}`)
    changedFieldKeys.push('workitem')
  }
  if (effortChanged) {
    const label = live.type === 'team' ? 'Effort' : 'Quantity'
    changeSummary.push(`${label}: ${live.effort} → ${targetEffortNum}`)
    changedFieldKeys.push('effort')
  }
  if (billingChanged) {
    changeSummary.push(`Billing: ${live.billingControlCategory} → ${targetBilling}`)
    changedFieldKeys.push('billingControlCategory')
  }
  if (expenseCostChanged) {
    changeSummary.push(`Cost: ${live.totalCost} → ${num(effectiveCost)}`)
    changedFieldKeys.push('expenseCost')
  } else if (costRateChanged) {
    changeSummary.push(`Cost Rate: ${live.costRate} → ${num(effectiveCost)}`)
    changedFieldKeys.push('expenseCost')
  }
  if (expenseRevenueChanged) {
    changeSummary.push(`Revenue: ${live.totalRevenue} → ${num(effectiveRevenue)}`)
    changedFieldKeys.push('expenseRevenue')
  } else if (revenueRateChanged) {
    changeSummary.push(`Revenue Rate: ${live.revenueRate} → ${num(effectiveRevenue)}`)
    changedFieldKeys.push('expenseRevenue')
  }

  return {
    matchedLive: live,
    action: 'update',
    guardErrors,
    changeSummary,
    costRateChanged,
    revenueRateChanged,
    needsLiveCostLookup,
    needsLiveRevenueLookup,
    effectiveCost,
    effectiveRevenue,
    changedFieldKeys,
  }
}

