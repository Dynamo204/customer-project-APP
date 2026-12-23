import { zipSync } from 'fflate'
import type { BillingContract } from '../services/projectService'

export type BillingDueDateTemplateWorkPackage = {
  id: string
  name: string
  type?: string
}

export type BillingDueDateTemplateInput = {
  projectId: string
  projectName?: string
  projectCurrency: string
  projectStartDate?: string // YYYY-MM-DD
  projectEndDate?: string // YYYY-MM-DD
  contracts: BillingContract[]
  workPackages?: BillingDueDateTemplateWorkPackage[]
}

export type BillingDueDateResultExportRow = {
  billingItem?: string
  billingItemLabel: string
  contractType: string
  billingDueDate: string // YYYY-MM-DD
  itemUsage?: string
  note?: string
  amount: string
  serviceStart: string // YYYY-MM-DD
  serviceEnd: string // YYYY-MM-DD
  processingStatus?: string
  billingPlanItem?: string
  status: string
  reason: string
}

const encoder = new TextEncoder()

function escapeXml(value: unknown): string {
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

function parseIsoDateParts(iso?: string): { year: number; month: number; day: number } | null {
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

function isoToExcelSerial(iso?: string): number | null {
  const parts = parseIsoDateParts(iso)
  if (!parts) return null
  const utcMs = Date.UTC(parts.year, parts.month - 1, parts.day)
  const epochMs = Date.UTC(1899, 11, 30)
  return Math.round((utcMs - epochMs) / 86400000)
}

function normalizeSapDateToIso(raw?: string): string {
  const text = String(raw || '').trim()
  if (!text) return ''
  const isoMatch = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:$|T)/)
  if (isoMatch) {
    const isoCandidate = `${isoMatch[1]}-${String(Number(isoMatch[2])).padStart(2, '0')}-${String(Number(isoMatch[3])).padStart(2, '0')}`
    if (parseIsoDateParts(isoCandidate)) return isoCandidate
  }
  const sapMatch = text.match(/\/Date\((-?\d+)(?:[+-]\d+)?\)\//)
  if (sapMatch) {
    const dt = new Date(Number(sapMatch[1]))
    if (!Number.isNaN(dt.getTime())) {
      return `${dt.getUTCFullYear()}-${String(dt.getUTCMonth() + 1).padStart(2, '0')}-${String(dt.getUTCDate()).padStart(2, '0')}`
    }
  }
  const namedMonth = text.match(/^(\d{1,2})[-\s]+([A-Za-z]{3,9})[-\s]+(\d{4})$/)
  if (namedMonth) {
    const months = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec']
    const monthIdx = months.indexOf(namedMonth[2].slice(0, 3).toLowerCase()) + 1
    if (monthIdx > 0) {
      const isoCandidate = `${namedMonth[3]}-${String(monthIdx).padStart(2, '0')}-${String(Number(namedMonth[1])).padStart(2, '0')}`
      if (parseIsoDateParts(isoCandidate)) return isoCandidate
    }
  }
  const dmy = text.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/)
  if (dmy) {
    const first = Number(dmy[1])
    const second = Number(dmy[2])
    const dmyCandidate = `${dmy[3]}-${String(second).padStart(2, '0')}-${String(first).padStart(2, '0')}`
    if (parseIsoDateParts(dmyCandidate)) return dmyCandidate
    if (second > 12 && first >= 1 && first <= 12) {
      const mdyCandidate = `${dmy[3]}-${String(first).padStart(2, '0')}-${String(second).padStart(2, '0')}`
      if (parseIsoDateParts(mdyCandidate)) return mdyCandidate
    }
  }
  return text
}

function formatDisplayDate(iso?: string): string {
  const normalized = normalizeSapDateToIso(iso)
  const parts = parseIsoDateParts(normalized)
  if (!parts) return iso || '—'
  return `${String(parts.day).padStart(2, '0')}/${String(parts.month).padStart(2, '0')}/${parts.year}`
}

function strCell(ref: string, value: string, styleIdx: number): string {
  if (!value) return `<c r="${ref}" s="${styleIdx}"/>`
  return `<c r="${ref}" s="${styleIdx}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(value)}</t></is></c>`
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

function formulaStrCell(ref: string, formula: string, styleIdx: number, cached = ''): string {
  if (cached) {
    return `<c r="${ref}" s="${styleIdx}" t="str"><f>${escapeXml(formula)}</f><v>${escapeXml(cached)}</v></c>`
  }
  return `<c r="${ref}" s="${styleIdx}"><f>${escapeXml(formula)}</f></c>`
}

function parseNumeric(raw: string | number | undefined | null): number {
  const cleaned = String(raw ?? '').replace(/,/g, '').trim()
  const n = Number(cleaned)
  return Number.isFinite(n) ? n : 0
}

export function normalizeDueDateBillingTypeLabel(contractType?: string): 'Fixed Price' | 'T&M' | 'Periodic Service' | 'Usage Based' {
  const lower = String(contractType || '').trim().toLowerCase()
  if (lower.includes('period')) return 'Periodic Service'
  if (lower.includes('usage')) return 'Usage Based'
  if (lower.includes('time') || lower.includes('t&m')) return 'T&M'
  return 'Fixed Price'
}

export function normalizeBillingItemNumber(billingItemId?: string): string {
  const trimmed = String(billingItemId || '').trim()
  if (!trimmed) return ''
  if (/^\d+$/.test(trimmed)) return trimmed.replace(/^0+/, '') || '0'
  return trimmed
}

export function formatBillingItemWorkPackageIds(contract: Pick<BillingContract, 'id' | 'workPackages'>): string {
  const seen = new Set<string>()
  const wpIds: string[] = []
  for (const wp of contract.workPackages || []) {
    const id = String(wp.id || '').trim()
    if (!id || seen.has(id.toUpperCase())) continue
    seen.add(id.toUpperCase())
    wpIds.push(id)
  }
  if (wpIds.length > 0) return wpIds.join(', ')
  return normalizeBillingItemNumber(contract.id) || String(contract.id || '').trim()
}

export function formatBillingItemWorkPackageNames(contract: Pick<BillingContract, 'id' | 'workPackages'>): string {
  const seenIds = new Set<string>()
  const wpNames: string[] = []
  for (const wp of contract.workPackages || []) {
    const id = String(wp.id || '').trim()
    const name = String(wp.name || '').trim() || id
    const dedupeKey = (id || name).toUpperCase()
    if (!name || !dedupeKey || seenIds.has(dedupeKey)) continue
    seenIds.add(dedupeKey)
    wpNames.push(name)
  }
  if (wpNames.length > 0) return wpNames.join(', ')
  return normalizeBillingItemNumber(contract.id) || String(contract.id || '').trim()
}

export function formatBillingItemOptionLabel(contract: Pick<BillingContract, 'id' | 'contractType' | 'workPackages'>): string {
  return formatBillingItemWorkPackageNames(contract)
}

type BillingItemLookupEntry = {
  billingItemNo: string
  workPackageNames: string
  billingType: 'Fixed Price' | 'T&M' | 'Periodic Service' | 'Usage Based'
  amountToBill: number
  remainingAmount: number | null
  currency: string
}

type ProjectWorkPackageEntry = {
  sno: number
  billingItemNo: string
  wpId: string
  wpName: string
  billingType: 'Fixed Price' | 'T&M' | 'Periodic Service' | 'Usage Based' | ''
  amountToBill: number | null
  remainingAmount: number | null
  currency: string
}

function buildBillingItemLookupEntries(input: BillingDueDateTemplateInput): BillingItemLookupEntry[] {
  const entries: BillingItemLookupEntry[] = []
  const seenItems = new Set<string>()

  for (let idx = 0; idx < (input.contracts || []).length; idx += 1) {
    const contract = input.contracts[idx]
    const billingItemNo = normalizeBillingItemNumber(contract.id) || String(idx + 1)
    if (seenItems.has(billingItemNo.toUpperCase())) continue
    seenItems.add(billingItemNo.toUpperCase())
    const billingType = normalizeDueDateBillingTypeLabel(contract.contractType)
    const amountToBill = Math.round(parseNumeric(contract.amountToBill) * 100) / 100
    const existingPlanAmount = (contract.dueDates || []).reduce((sum, d) => sum + parseNumeric(d.amount), 0)
    const isFixedOrPeriodic = billingType === 'Fixed Price' || billingType === 'Periodic Service'
    const remainingAmount = isFixedOrPeriodic ? Math.max(0, Number((amountToBill - existingPlanAmount).toFixed(2))) : null
    entries.push({
      billingItemNo,
      workPackageNames: formatBillingItemWorkPackageNames(contract),
      billingType,
      amountToBill,
      remainingAmount,
      currency: contract.currency || input.projectCurrency || 'INR',
    })
  }

  // Ensure every Billing Item has a unique Work Package Name key for exact INDEX/MATCH lookup from Col B
  const nameCounts = new Map<string, number>()
  for (const entry of entries) {
    const key = entry.workPackageNames.trim().toLowerCase()
    nameCounts.set(key, (nameCounts.get(key) || 0) + 1)
  }
  for (const entry of entries) {
    const key = entry.workPackageNames.trim().toLowerCase()
    if ((nameCounts.get(key) || 0) > 1) {
      entry.workPackageNames = `${entry.workPackageNames} (Item ${entry.billingItemNo})`
    }
  }

  return entries
}

function buildProjectWorkPackageEntries(input: BillingDueDateTemplateInput): ProjectWorkPackageEntry[] {
  const entries: ProjectWorkPackageEntry[] = []
  const seenWpIds = new Set<string>()
  let sno = 1

  for (let idx = 0; idx < (input.contracts || []).length; idx += 1) {
    const contract = input.contracts[idx]
    const billingItemNo = normalizeBillingItemNumber(contract.id) || String(idx + 1)
    const billingType = normalizeDueDateBillingTypeLabel(contract.contractType)
    const amountToBill = parseNumeric(contract.amountToBill)
    const existingPlanAmount = (contract.dueDates || []).reduce((sum, d) => sum + parseNumeric(d.amount), 0)
    const isFixedOrPeriodic = billingType === 'Fixed Price' || billingType === 'Periodic Service'
    const remainingAmount = isFixedOrPeriodic ? Number((amountToBill - existingPlanAmount).toFixed(2)) : null
    const currency = contract.currency || input.projectCurrency || 'INR'

    if (contract.workPackages && contract.workPackages.length > 0) {
      for (const wp of contract.workPackages) {
        const wpId = (wp.id || contract.id || '').trim()
        if (!wpId || seenWpIds.has(wpId.toUpperCase())) continue
        seenWpIds.add(wpId.toUpperCase())
        entries.push({
          sno: sno++,
          billingItemNo,
          wpId,
          wpName: (wp.name || '').trim() || wpId,
          billingType,
          amountToBill,
          remainingAmount,
          currency,
        })
      }
    } else {
      const fallbackId = billingItemNo
      if (fallbackId && !seenWpIds.has(`ITEM:${fallbackId.toUpperCase()}`)) {
        seenWpIds.add(`ITEM:${fallbackId.toUpperCase()}`)
        entries.push({
          sno: sno++,
          billingItemNo,
          wpId: fallbackId,
          wpName: `Billing Item ${fallbackId}`,
          billingType,
          amountToBill,
          remainingAmount,
          currency,
        })
      }
    }
  }

  for (const wp of input.workPackages || []) {
    const wpId = (wp.id || '').trim()
    if (!wpId || seenWpIds.has(wpId.toUpperCase())) continue
    seenWpIds.add(wpId.toUpperCase())
    entries.push({
      sno: sno++,
      billingItemNo: '',
      wpId,
      wpName: (wp.name || '').trim() || wpId,
      billingType: '',
      amountToBill: null,
      remainingAmount: null,
      currency: input.projectCurrency || 'INR',
    })
  }

  return entries
}

const UPLOAD_HEADERS: Array<{ label: string; width: number }> = [
  { label: 'Billing Item', width: 16 },
  { label: 'Work Package Name', width: 44 },
  { label: 'Billing Type', width: 22 },
  { label: 'Date', width: 22 },
  { label: 'Amount', width: 18 },
  { label: 'Service Start Date', width: 24 },
  { label: 'Service End Date', width: 24 },
  { label: 'Processing Status', width: 26 },
]

const RESULT_EXTRA_HEADERS: Array<{ label: string; width: number }> = [
  { label: 'Billing Plan Item', width: 22 },
  { label: 'Status', width: 16 },
  { label: 'Reason', width: 50 },
]

export function normalizeBillingDueDateProcessingStatus(status?: string): string {
  const trimmed = String(status || '').trim()
  if (!trimmed) return ''
  const upper = trimmed.toUpperCase()
  if (upper === 'A') return 'Open'
  if (upper === 'E') return 'Billing requested'
  if (upper === 'C') return 'Invoiced'
  return trimmed
}

export function isProcessedBillingDueDateStatus(status?: string): boolean {
  const raw = String(status || '').trim()
  const lower = raw.toLowerCase()
  const upper = raw.toUpperCase()
  if (upper === 'E' || upper === 'C') return true
  return lower.includes('invoiced') || lower.includes('requested') || lower.includes('complete')
}

function processingStatusStyleIndex(status?: string): number {
  const lower = normalizeBillingDueDateProcessingStatus(status).toLowerCase()
  if (lower.includes('invoiced') || lower.includes('complete')) return 36
  if (lower.includes('requested')) return 35
  if (lower === 'open') return 34
  return 33
}

function estimateWrapRowHeight(wpText: string, colWidth = 44, minHeight = 22): number {
  const clean = String(wpText || '').trim()
  if (!clean) return minHeight
  const charsPerLine = Math.max(18, Math.floor(colWidth * 0.92))
  const lines = clean.split(/\r?\n/).reduce((sum, seg) => sum + Math.max(1, Math.ceil(seg.trim().length / charsPerLine)), 0)
  return Math.max(minHeight, lines * 15 + 7)
}

function buildStylesXml(): string {
  // Style indices:
  // 0: default
  // 1: dark navy header (#17365D, white bold, wrapped, centered, LOCKED)
  // 2: normal input cell (thin border, UNLOCKED, wrapped)
  // 3: date input cell (dd-mmm-yyyy, thin border, right aligned, UNLOCKED)
  // 4: amount input cell (#,##0.00, thin border, right aligned, UNLOCKED)
  // 5: title banner (navy fill, 13pt bold white)
  // 6: subtitle note (soft fill, italic)
  // 7: legend section header (navy fill, white bold)
  // 8: legend body (wrapped, thin border)
  // 9: Fixed Price sample fill (wrapped)
  // 10: T&M sample fill (wrapped)
  // 11: Periodic Service sample fill (wrapped)
  // 12: Usage Based sample fill (wrapped)
  // 13: Red warning swatch
  // 14: Amber warning swatch
  // 15: Status Success / Invoiced (soft green bold, LOCKED)
  // 16: Status Failed (soft red bold, LOCKED)
  // 17: Status Unknown / Open (soft amber bold, LOCKED)
  // 18: Auto-filled locked cell (#F7F7F7, wrapped, LOCKED)
  // 19-22: Sample dates (Fixed, T&M, Periodic, Usage)
  // 23-24: Sample amounts (Fixed, Periodic)
  // 25: Disabled / non-editable cell (#F7F7F7, muted text, LOCKED)
  // 26: Success locked text cell (#EFF6EC, dark green text, wrapped, LOCKED)
  // 27: Success locked date cell (dd-mmm-yyyy, #EFF6EC, LOCKED)
  // 28: Success locked amount cell (#,##0.00, #EFF6EC, LOCKED)
  // 29: Locked read-only result metadata cell (#F7F7F7, wrapped, LOCKED)
  // 30: Locked processed date cell (#F7F7F7, right aligned, LOCKED)
  // 31: Locked processed amount cell (#F7F7F7, right aligned, LOCKED)
  // 32: Unused legacy blue status cell
  // 33: Processing Status New (centered, light #F7F7F7 fill, LOCKED)
  // 34: Processing Status Open (#92400E bold text, light #F7F7F7 fill, centered, LOCKED)
  // 35: Processing Status Billing requested (#0A6ED1 bold text, greyed-out #E2E8F0 fill, centered, LOCKED)
  // 36: Processing Status Invoiced / Complete (#166534 bold text, greyed-out #E2E8F0 fill, centered, LOCKED)
  // 37: Text-formatted editable cell (Dropdown Values Billing Item)
  // 38: Locked greyed-out text cell (#E2E8F0, muted #64748B text, wrapped, LOCKED)
  // 39: Locked greyed-out date cell (dd-mmm-yyyy, #E2E8F0, muted #64748B text, LOCKED)
  // 40: Locked greyed-out amount cell (#,##0.00, #E2E8F0, muted #64748B text, LOCKED)
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="2">
    <numFmt numFmtId="164" formatCode="dd-mmm-yyyy"/>
    <numFmt numFmtId="165" formatCode="#,##0.00"/>
  </numFmts>
  <fonts count="10">
    <font><sz val="11"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="13"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><i/><sz val="10"/><color rgb="FF334155"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF166534"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF9C0006"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF92400E"/><name val="Calibri"/></font>
    <font><sz val="11"/><color rgb="FF1E293B"/><name val="Calibri"/></font>
    <font><sz val="11"/><color rgb="FF64748B"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF0A6ED1"/><name val="Calibri"/></font>
  </fonts>
  <fills count="13">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF17365D"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF7F7F7"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFDF3EE"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEEF5FC"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEFF6EC"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFDF8E7"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF7F7F7"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FF94A3B8"/></left>
      <right style="thin"><color rgb="FF94A3B8"/></right>
      <top style="thin"><color rgb="FF94A3B8"/></top>
      <bottom style="thin"><color rgb="FF94A3B8"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="41">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="0"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="0"/></xf>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="0"/></xf>
    <xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="3" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="1" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="5" fillId="9" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="6" fillId="10" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="4" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="5" fillId="9" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="6" fillId="10" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="7" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <xf numFmtId="164" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="6" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="8" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="12" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="4" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <xf numFmtId="164" fontId="4" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="165" fontId="4" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="11" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <xf numFmtId="164" fontId="7" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="165" fontId="7" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="9" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="11" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="6" fillId="11" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="9" fillId="12" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="4" fillId="12" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="49" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="0"/></xf>
    <xf numFmtId="0" fontId="8" fillId="12" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <xf numFmtId="164" fontId="8" fillId="12" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="165" fontId="8" fillId="12" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="1"/></xf>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
  <dxfs count="7">
    <dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>
    <dxf><font><b/><color rgb="FF92400E"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/><bgColor rgb="FFFEF3C7"/></patternFill></fill></dxf>
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFDF3EE"/><bgColor rgb="FFFDF3EE"/></patternFill></fill></dxf>
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFEEF5FC"/><bgColor rgb="FFEEF5FC"/></patternFill></fill></dxf>
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFEFF6EC"/><bgColor rgb="FFEFF6EC"/></patternFill></fill></dxf>
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFDF8E7"/><bgColor rgb="FFFDF8E7"/></patternFill></fill></dxf>
    <dxf><font><color rgb="FF64748B"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/><bgColor rgb="FFE2E8F0"/></patternFill></fill></dxf>
  </dxfs>
</styleSheet>`
}

function buildLegendSheetXml(input: BillingDueDateTemplateInput): string {
  const startDisp = formatDisplayDate(input.projectStartDate)
  const endDisp = formatDisplayDate(input.projectEndDate)
  const colAWidth = 24
  const colBWidth = 42
  const colCWidth = 98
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
  const bannerText = `Project: ${input.projectId}${input.projectName ? ` (${input.projectName})` : ''} | Currency: ${input.projectCurrency} | Project Duration: ${startDisp} to ${endDisp}`
  const legendRows: Array<{ r: number; a: string; b: string; c: string; styleAB: number }> = [
    {
      r: 3,
      a: 'Work Package Name & Billing Item',
      b: 'Col B: Work Package Name Dropdown -> Col A & Col C Auto-Fill',
      c: 'Existing SAP due dates are shown at the top of Upload Data with their Billing Item number, assigned Work Package Names, and live Processing Status. Open rows are editable (Date, Amount for Fixed/Periodic, Service Start/End for Periodic). Billing requested, Invoiced, and Complete rows are locked and greyed out. Below them, blank rows let you select a Work Package Name from the Col B dropdown — Col A (Billing Item), Col C (Billing Type), and Col H (Processing Status) auto-fill automatically.',
      styleAB: 8,
    },
    {
      r: 4,
      a: 'Cumulative Amount Rule',
      b: 'Fixed Price & Periodic Service ONLY',
      c: 'Cumulative total across ALL due dates for a Billing Item (existing untouched SAP rows + edited Open rows + new rows) CANNOT exceed Amount to Be Billed. Entering a higher amount shows a Stop popup alert (and turns RED if pasted — check the Project Work Packages tab for Amount to Be Billed / Remaining Amount). Entering less than Amount to Be Billed (partial / phased schedule) is allowed with AMBER warning on Amount and RED Remaining Amount in the Project Work Packages tab until Remaining Amount reaches 0.',
      styleAB: 14,
    },
    {
      r: 5,
      a: 'Processing Status',
      b: 'Open (A) • New • Billing requested (E) • Invoiced (C) • Complete*',
      c: 'Open (A): Editable (Date; Amount for Fixed/Periodic; Service Start/End for Periodic). New (blank rows): Editable. Billing requested (E), Invoiced (C), and Complete*: Greyed out & locked read-only (matches live SAP & Manual portal).',
      styleAB: 14,
    },
    {
      r: 6,
      a: 'Billing Type',
      b: 'Fixed Price',
      c: 'Date (DD-MMM-YYYY, e.g. 25-Dec-2026) and Amount (numeric-only > 0) are editable. Service Start Date and Service End Date are grayed out and non-editable. Cumulative Amount cannot exceed Amount to Be Billed (Stop popup blocks higher amounts; partial / phased schedule is allowed).',
      styleAB: 9,
    },
    {
      r: 7,
      a: 'Billing Type',
      b: 'T&M',
      c: 'Date field is editable (DD-MMM-YYYY, e.g. 25-Dec-2026). Amount, Service Start Date, and Service End Date are grayed out and non-editable.',
      styleAB: 10,
    },
    {
      r: 8,
      a: 'Billing Type',
      b: 'Periodic Service',
      c: 'Date, Service Start Date, and Service End Date (DD-MMM-YYYY) and Amount (numeric > 0) are all editable and required. Cumulative Amount cannot exceed Amount to Be Billed (Stop popup blocks higher amounts; partial / phased schedule is allowed).',
      styleAB: 11,
    },
    {
      r: 9,
      a: 'Billing Type',
      b: 'Usage Based',
      c: 'Date field is editable (DD-MMM-YYYY, e.g. 25-Dec-2026). Amount, Service Start Date, and Service End Date are grayed out and non-editable.',
      styleAB: 12,
    },
  ]
  const rows: string[] = [
    `<row r="1" ht="${legendRowHeight([[bannerText, colAWidth + colBWidth + colCWidth]], 26)}" customHeight="1">${strCell('A1', bannerText, 6)}${strCell('B1', '', 6)}${strCell('C1', '', 6)}</row>`,
    `<row r="2" ht="28" customHeight="1">${strCell('A2', 'Billing Field', 7)}${strCell('B2', 'Allowed values / format', 7)}${strCell('C2', 'Instructions', 7)}</row>`,
    ...legendRows.map(item => {
      const ht = legendRowHeight([[item.a, colAWidth], [item.b, colBWidth], [item.c, colCWidth]], 28)
      return `<row r="${item.r}" ht="${ht}" customHeight="1">${strCell(`A${item.r}`, item.a, item.styleAB)}${strCell(`B${item.r}`, item.b, item.styleAB)}${strCell(`C${item.r}`, item.c, 8)}</row>`
    }),
  ]

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:C9"/>
  <sheetViews><sheetView showGridLines="1" workbookViewId="0"><selection activeCell="A2" sqref="A2"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="22"/>
  <cols>
    <col min="1" max="1" width="${colAWidth}" customWidth="1"/>
    <col min="2" max="2" width="${colBWidth}" customWidth="1"/>
    <col min="3" max="3" width="${colCWidth}" customWidth="1"/>
  </cols>
  <sheetData>${rows.join('')}</sheetData>
  <mergeCells count="1">
    <mergeCell ref="A1:C1"/>
  </mergeCells>
</worksheet>`
}

function buildProjectWorkPackagesSheetXml(
  entries: ProjectWorkPackageEntry[],
  projectCurrency: string,
  uploadTotalRows?: number,
): string {
  const cols = [
    { label: 'S.No', width: 10 },
    { label: 'Billing Item', width: 16 },
    { label: 'WP ID', width: 24 },
    { label: 'WP Name', width: 38 },
    { label: 'Billing Type', width: 32 },
    { label: 'Amount to Be Billed', width: 24 },
    { label: 'Remaining Amount', width: 22 },
    { label: 'Currency', width: 14 },
  ]
  const rows: string[] = [
    `<row r="1" ht="30" customHeight="1">${cols.map((c, i) => strCell(`${colLetter(i)}1`, c.label, 1)).join('')}</row>`,
  ]

  entries.forEach((entry, idx) => {
    const r = idx + 2
    const billingTypeText = entry.billingType || '(Not Assigned to Billing Item)'
    const isFixedOrPeriodic = entry.billingType === 'Fixed Price' || entry.billingType === 'Periodic Service'
    const useLiveFormula = Boolean(
      uploadTotalRows && uploadTotalRows >= 2 && entry.billingItemNo && entry.amountToBill !== null && isFixedOrPeriodic,
    )
    const remainingCell = useLiveFormula
      ? `<c r="G${r}" s="4"><f>${escapeXml(`F${r}-SUMIFS('Upload Data'!$E$2:$E$${uploadTotalRows},'Upload Data'!$A$2:$A$${uploadTotalRows},B${r})`)}</f>${entry.remainingAmount !== null ? `<v>${entry.remainingAmount}</v>` : ''}</c>`
      : (entry.remainingAmount !== null ? numCell(`G${r}`, entry.remainingAmount, 4) : strCell(`G${r}`, '', 2))

    rows.push(`<row r="${r}" ht="22" customHeight="1">${[
      numCell(`A${r}`, entry.sno, 2),
      strCell(`B${r}`, entry.billingItemNo || '—', 2),
      strCell(`C${r}`, entry.wpId, 2),
      strCell(`D${r}`, entry.wpName, 2),
      strCell(`E${r}`, billingTypeText, 2),
      entry.amountToBill !== null ? numCell(`F${r}`, entry.amountToBill, 4) : strCell(`F${r}`, '', 2),
      remainingCell,
      strCell(`H${r}`, entry.currency || projectCurrency, 2),
    ].join('')}</row>`)
  })

  if (!entries.length) {
    rows.push(`<row r="2" ht="22" customHeight="1">${[
      numCell('A2', 1, 2),
      strCell('B2', '—', 2),
      strCell('C2', '(No Work Packages found)', 2),
      strCell('D2', '', 2),
      strCell('E2', '', 2),
      strCell('F2', '', 4),
      strCell('G2', '', 4),
      strCell('H2', projectCurrency, 2),
    ].join('')}</row>`)
  }

  const colTags = cols.map((c, i) => `<col min="${i + 1}" max="${i + 1}" width="${c.width}" customWidth="1"/>`).join('')
  const lastRow = Math.max(2, entries.length + 1)
  const remainingCfRule = escapeXml(
    'AND(TRIM($B2)<>"",TRIM($B2)<>"—",OR(ISNUMBER(SEARCH("fixed",$E2)),ISNUMBER(SEARCH("periodic",$E2))),ISNUMBER(G2),ABS(G2)>0.01)',
  )
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:H${lastRow}"/>
  <sheetViews><sheetView showGridLines="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="22"/>
  <cols>${colTags}</cols>
  <sheetData>${rows.join('')}</sheetData>
  <autoFilter ref="A1:H${lastRow}"/>
  <conditionalFormatting sqref="G2:G${lastRow}">
    <cfRule type="expression" dxfId="0" priority="1" stopIfTrue="1"><formula>${remainingCfRule}</formula></cfRule>
  </conditionalFormatting>
</worksheet>`
}

function buildSampleDataSheetXml(billingItems: BillingItemLookupEntry[]): string {
  const findItem = (type: BillingItemLookupEntry['billingType']) => billingItems.find(e => e.billingType === type)
  const fixedItem = findItem('Fixed Price')
  const tmItem = findItem('T&M')
  const periodicItem = findItem('Periodic Service')
  const usageItem = findItem('Usage Based')

  const headerCells = UPLOAD_HEADERS.map((h, i) => strCell(`${colLetter(i)}1`, h.label, 1)).join('')
  const colTags = UPLOAD_HEADERS.map((h, i) => `<col min="${i + 1}" max="${i + 1}" width="${h.width}" customWidth="1"/>`).join('')

  const sampleAmountFor = (item?: BillingItemLookupEntry, fallback = 50000) => {
    if (!item) return fallback
    const refAmt = item.amountToBill > 0 ? item.amountToBill : fallback
    return Math.round(refAmt * 100) / 100
  }

  const allTypeSamples: Array<{
    itemNo: string
    wps: string
    bType: 'Fixed Price' | 'T&M' | 'Periodic Service' | 'Usage Based'
    date: string
    amount: number | null
    start: string
    end: string
  }> = [
    {
      itemNo: fixedItem?.billingItemNo || '1',
      wps: fixedItem?.workPackageNames || 'WP Test 01',
      bType: 'Fixed Price',
      date: '2026-11-01',
      amount: sampleAmountFor(fixedItem, 50000),
      start: '',
      end: '',
    },
    {
      itemNo: tmItem?.billingItemNo || '2',
      wps: tmItem?.workPackageNames || 'WP Test 02',
      bType: 'T&M',
      date: '2026-11-01',
      amount: null,
      start: '',
      end: '',
    },
    {
      itemNo: periodicItem?.billingItemNo || '3',
      wps: periodicItem?.workPackageNames || 'WP Test 03',
      bType: 'Periodic Service',
      date: '2026-11-01',
      amount: sampleAmountFor(periodicItem, 50000),
      start: '2026-10-01',
      end: '2026-10-30',
    },
    {
      itemNo: usageItem?.billingItemNo || '4',
      wps: usageItem?.workPackageNames || 'WP Test 04',
      bType: 'Usage Based',
      date: '2026-11-01',
      amount: null,
      start: '',
      end: '',
    },
  ]

  const sampleRowsSpec = allTypeSamples

  const rows: string[] = [`<row r="1" ht="30" customHeight="1">${headerCells}</row>`]

  sampleRowsSpec.forEach((item, idx) => {
    const r = idx + 2
    const rowStyle = item.bType === 'Fixed Price' ? 9 : item.bType === 'T&M' ? 10 : item.bType === 'Periodic Service' ? 11 : 12
    const dateStyle = item.bType === 'Fixed Price' ? 19 : item.bType === 'T&M' ? 20 : item.bType === 'Periodic Service' ? 21 : 22
    const amountCell = item.amount !== null
      ? numCell(`E${r}`, item.amount, item.bType === 'Fixed Price' ? 23 : 24)
      : strCell(`E${r}`, '', 25)
    const startCell = item.bType === 'Periodic Service' ? dateCell(`F${r}`, item.start, 21) : strCell(`F${r}`, '', 25)
    const endCell = item.bType === 'Periodic Service' ? dateCell(`G${r}`, item.end, 21) : strCell(`G${r}`, '', 25)
    const ht = estimateWrapRowHeight(item.wps)
    rows.push(`<row r="${r}" ht="${ht}" customHeight="1">${[
      strCell(`A${r}`, item.itemNo, rowStyle),
      strCell(`B${r}`, item.wps, rowStyle),
      strCell(`C${r}`, item.bType, rowStyle),
      dateCell(`D${r}`, item.date, dateStyle),
      amountCell,
      startCell,
      endCell,
      strCell(`H${r}`, 'Open', 34),
    ].join('')}</row>`)
  })

  const lastRow = sampleRowsSpec.length + 1
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:H${lastRow}"/>
  <sheetViews><sheetView showGridLines="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="22"/>
  <cols>${colTags}</cols>
  <sheetData>${rows.join('')}</sheetData>
  <autoFilter ref="A1:H${lastRow}"/>
</worksheet>`
}

function buildDropdownValuesSheetXml(billingItems: BillingItemLookupEntry[]): string {
  const items = billingItems.length
    ? billingItems
    : [{
      billingItemNo: '(No Billing Items found in SAP)',
      workPackageNames: '',
      billingType: 'Fixed Price' as const,
      amountToBill: 0,
      remainingAmount: null,
      currency: 'INR',
    }]
  const maxRows = Math.max(items.length, 1)

  const headers = [
    'Billing Item',
    'Assigned Work Package Names',
    'Billing Type',
    'Amount to Be Billed',
    'Remaining Amount',
    'Not Applicable',
  ]
  const rows: string[] = [
    `<row r="1" ht="22" customHeight="1">${headers.map((h, i) => strCell(`${colLetter(i)}1`, h, 1)).join('')}</row>`,
  ]

  for (let i = 0; i < maxRows; i += 1) {
    const r = i + 2
    const item = items[i]
    const cells: string[] = []
    if (item) {
      const isFixedOrPeriodic = item.billingType === 'Fixed Price' || item.billingType === 'Periodic Service'
      cells.push(strCell(`A${r}`, item.billingItemNo, 37))
      cells.push(strCell(`B${r}`, item.workPackageNames, 2))
      cells.push(strCell(`C${r}`, item.billingType, 2))
      cells.push(isFixedOrPeriodic ? numCell(`D${r}`, item.amountToBill, 4) : numCell(`D${r}`, 0, 4))
      if (item.remainingAmount !== null) cells.push(numCell(`E${r}`, item.remainingAmount, 4))
    }
    rows.push(`<row r="${r}">${cells.join('')}</row>`)
  }

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:F${maxRows + 1}"/>
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="18"/>
  <cols>
    <col min="1" max="1" width="18" customWidth="1"/>
    <col min="2" max="2" width="44" customWidth="1"/>
    <col min="3" max="3" width="22" customWidth="1"/>
    <col min="4" max="4" width="22" customWidth="1"/>
    <col min="5" max="5" width="22" customWidth="1"/>
    <col min="6" max="6" width="16" customWidth="1"/>
  </cols>
  <sheetData>${rows.join('')}</sheetData>
</worksheet>`
}

function contiguousRowRuns(rowNumbers: number[]): Array<[number, number]> {
  if (!rowNumbers.length) return []
  const sorted = [...new Set(rowNumbers)].sort((a, b) => a - b)
  const runs: Array<[number, number]> = []
  let start = sorted[0]
  let end = sorted[0]
  for (let i = 1; i < sorted.length; i += 1) {
    if (sorted[i] === end + 1) {
      end = sorted[i]
    } else {
      runs.push([start, end])
      start = sorted[i]
      end = sorted[i]
    }
  }
  runs.push([start, end])
  return runs
}

function buildUploadDataSheetXml(
  billingItems: BillingItemLookupEntry[],
  itemEndRow: number,
  contracts: BillingContract[],
  resultRows?: BillingDueDateResultExportRow[],
): { xml: string; totalRows: number } {
  const includeResults = Array.isArray(resultRows)
  const headers = includeResults ? [...UPLOAD_HEADERS, ...RESULT_EXTRA_HEADERS] : [...UPLOAD_HEADERS]
  const lastCol = colLetter(headers.length - 1)
  const dimLastCol = lastCol
  const wpByItemNo = new Map(billingItems.map(item => [item.billingItemNo.toUpperCase(), item]))

  const existingDueRows: Array<{
    billingItemNo: string
    workPackageNames: string
    billingType: 'Fixed Price' | 'T&M' | 'Periodic Service' | 'Usage Based'
    dateIso: string
    amount: number | null
    serviceStartIso: string
    serviceEndIso: string
    processingStatus: string
    billingPlanItem: string
    isLocked: boolean
  }> = []

  if (!includeResults) {
    for (let idx = 0; idx < (contracts || []).length; idx += 1) {
      const contract = contracts[idx]
      const billingItemNo = normalizeBillingItemNumber(contract.id) || String(idx + 1)
      const billingItemEntry = billingItems.find(e => e.billingItemNo.toUpperCase() === billingItemNo.toUpperCase())
      const workPackageNames = billingItemEntry?.workPackageNames || formatBillingItemWorkPackageNames(contract)
      const billingType = normalizeDueDateBillingTypeLabel(contract.contractType)
      const isFixedOrPeriodic = billingType === 'Fixed Price' || billingType === 'Periodic Service'
      const isPeriodic = billingType === 'Periodic Service'
      for (const due of contract.dueDates || []) {
        const dateIso = normalizeSapDateToIso(due.date)
        if (!dateIso) continue
        const amt = isFixedOrPeriodic && String(due.amount || '').trim() ? parseNumeric(due.amount) : null
        const processingStatus = normalizeBillingDueDateProcessingStatus(due.processingStatus) || 'Open'
        const uriKey = String(due.sapPlanUri || '').match(/BillingPlanItem='([^']+)'/i)?.[1] || ''
        const billingPlanItem = String(due.billingPlanItem || uriKey).trim()
        existingDueRows.push({
          billingItemNo,
          workPackageNames,
          billingType,
          dateIso,
          amount: amt !== null && amt > 0 ? amt : null,
          serviceStartIso: isPeriodic ? normalizeSapDateToIso(due.serviceStart) : '',
          serviceEndIso: isPeriodic ? normalizeSapDateToIso(due.serviceEnd) : '',
          processingStatus,
          billingPlanItem,
          isLocked: isProcessedBillingDueDateStatus(processingStatus),
        })
      }
    }
  }

  const newStartRow = includeResults ? 2 : existingDueRows.length + 2
  const totalRows = includeResults
    ? Math.max(resultRows.length + 1, 2)
    : Math.max(existingDueRows.length + Math.max(billingItems.length, 100) + 1, 2)

  const colTags = headers.map((h, i) => `<col min="${i + 1}" max="${i + 1}" width="${h.width}" customWidth="1"/>`).join('')
  const headerCells = headers.map((h, i) => strCell(`${colLetter(i)}1`, h.label, 1)).join('')

  // Auto-lookup Billing Item (Col A) & Billing Type (Col C) from 'Dropdown Values' sheet by Col B (Work Package Name)
  const autoBillingItemFormulaFor = (r: number) =>
    `IF(TRIM($B${r})="","",IFERROR(INDEX('Dropdown Values'!$A$2:$A$${itemEndRow},MATCH(TRIM($B${r}),'Dropdown Values'!$B$2:$B$${itemEndRow},0)),""))`
  const autoBillingTypeFormulaFor = (r: number) =>
    `IF(TRIM($B${r})="","",IFERROR(INDEX('Dropdown Values'!$C$2:$C$${itemEndRow},MATCH(TRIM($B${r}),'Dropdown Values'!$B$2:$B$${itemEndRow},0)),""))`
  // Workbook-scoped named-range lookup (zero hidden/extra columns, zero cross-sheet '!' in CF/DV)
  const billableLimitExprFor = (r: number) =>
    `IFERROR(INDEX(BD_Limits,MATCH(TRIM($A${r}),BD_Items,0)),0)`

  const newRowProcessingStatusFormula = (r: number) =>
    `IF(AND(TRIM($B${r})="",TRIM($D${r})=""),"","New")`

  const rowsXml: string[] = [`<row r="1" ht="30" customHeight="1">${headerCells}</row>`]
  const nonSuccessResultRows: number[] = []

  const existingOpenRows: number[] = []
  if (includeResults) {
    resultRows.forEach((row, idx) => {
      const r = idx + 2
      const statusLower = (row.status || '').trim().toLowerCase()
      const isSuccess = statusLower === 'success'
      if (!isSuccess) nonSuccessResultRows.push(r)
      const statusStyle = isSuccess ? 15 : statusLower === 'failed' ? 16 : statusLower ? 17 : 29
      const normType = row.contractType ? normalizeDueDateBillingTypeLabel(row.contractType) : ''
      const hasKnownType = Boolean(row.contractType && row.contractType !== '—')
      const isFixedOrPeriodic = normType === 'Fixed Price' || normType === 'Periodic Service'
      const isPeriodic = normType === 'Periodic Service'
      const rowProcessingStatus = normalizeBillingDueDateProcessingStatus(row.processingStatus) || (isSuccess ? 'Open' : 'New')
      const rowLockedInSap = isProcessedBillingDueDateStatus(rowProcessingStatus)
      const itemNo = normalizeBillingItemNumber(row.billingItem)
      const lookupEntry = itemNo ? wpByItemNo.get(itemNo.toUpperCase()) : undefined
      const displayWpNames = lookupEntry?.workPackageNames || row.billingItemLabel || ''
      const isEditableNewResult = !isSuccess && !rowLockedInSap && !row.billingPlanItem
      const itemStyle = isSuccess ? 26 : (rowLockedInSap ? 38 : 18)
      const wpStyle = isSuccess ? 26 : (rowLockedInSap ? 38 : (isEditableNewResult ? 2 : 18))
      const typeStyle = isSuccess ? 26 : (rowLockedInSap ? 38 : 18)
      const dateStyle = isSuccess ? 27 : (rowLockedInSap ? 39 : 3)
      const rawAmtTrimmed = row.amount.replace(/,/g, '').trim()
      const hasAmountInput = Boolean(rawAmtTrimmed)
      const hasServiceDateInput = Boolean(row.serviceStart.trim() || row.serviceEnd.trim())
      const amountStyle = isSuccess ? 28 : (rowLockedInSap ? (isFixedOrPeriodic ? 40 : 25) : (isFixedOrPeriodic || !hasKnownType || hasAmountInput ? 4 : 25))
      const serviceDateStyle = isSuccess ? 27 : (rowLockedInSap ? (isPeriodic ? 39 : 25) : (isPeriodic || !hasKnownType || hasServiceDateInput ? 3 : 25))
      const metaStyle = isSuccess ? 26 : 29
      const procStyle = isSuccess ? 26 : processingStatusStyleIndex(rowProcessingStatus)
      const parsedAmount = rawAmtTrimmed ? Number(rawAmtTrimmed) : null
      const isStrictPositiveAmount = /^\d{1,13}(?:\.\d{1,2})?$/.test(rawAmtTrimmed) && parsedAmount !== null && Number.isFinite(parsedAmount) && parsedAmount > 0
      const ht = estimateWrapRowHeight(displayWpNames)
      rowsXml.push(`<row r="${r}" ht="${ht}" customHeight="1">${[
        isEditableNewResult
          ? formulaStrCell(`A${r}`, autoBillingItemFormulaFor(r), itemStyle, itemNo)
          : strCell(`A${r}`, itemNo, itemStyle),
        strCell(`B${r}`, displayWpNames, wpStyle),
        isSuccess
          ? strCell(`C${r}`, normType, 26)
          : (rowLockedInSap
            ? strCell(`C${r}`, hasKnownType ? normType : '', typeStyle)
            : formulaStrCell(`C${r}`, autoBillingTypeFormulaFor(r), typeStyle, hasKnownType ? normType : '')),
        dateCell(`D${r}`, row.billingDueDate, dateStyle),
        isStrictPositiveAmount ? numCell(`E${r}`, parsedAmount, amountStyle) : strCell(`E${r}`, rawAmtTrimmed, amountStyle),
        dateCell(`F${r}`, row.serviceStart, serviceDateStyle),
        dateCell(`G${r}`, row.serviceEnd, serviceDateStyle),
        strCell(`H${r}`, rowProcessingStatus, procStyle),
        strCell(`I${r}`, row.billingPlanItem || '', metaStyle),
        strCell(`J${r}`, row.status || '', statusStyle),
        strCell(`K${r}`, row.reason || '', metaStyle),
      ].join('')}</row>`)
    })
  } else {
    // 1. Pre-load existing SAP Billing Due Dates (strictly A–H, zero hidden/extra columns):
    //    - Open rows: editable Date (and Amount for Fixed/Periodic, Service Start/End for Periodic)
    //    - Billing requested / Invoiced / Complete rows: greyed out & locked read-only
    existingDueRows.forEach((existing, idx) => {
      const r = idx + 2
      const isFixedOrPeriodic = existing.billingType === 'Fixed Price' || existing.billingType === 'Periodic Service'
      const isPeriodic = existing.billingType === 'Periodic Service'
      const isOpenEditable = !existing.isLocked
      if (isOpenEditable) existingOpenRows.push(r)
      const procStyle = processingStatusStyleIndex(existing.processingStatus)
      const readOnlyMetaStyle = isOpenEditable ? 18 : 38
      const dateStyle = isOpenEditable ? 3 : 39
      const amountStyle = isFixedOrPeriodic ? (isOpenEditable ? 4 : 40) : 25
      const serviceDateStyle = isPeriodic ? (isOpenEditable ? 3 : 39) : 25
      const ht = estimateWrapRowHeight(existing.workPackageNames)
      rowsXml.push(`<row r="${r}" ht="${ht}" customHeight="1">${[
        strCell(`A${r}`, existing.billingItemNo, readOnlyMetaStyle),
        strCell(`B${r}`, existing.workPackageNames, readOnlyMetaStyle),
        strCell(`C${r}`, existing.billingType, readOnlyMetaStyle),
        dateCell(`D${r}`, existing.dateIso, dateStyle),
        isFixedOrPeriodic && existing.amount !== null
          ? numCell(`E${r}`, existing.amount, amountStyle)
          : strCell(`E${r}`, '', amountStyle),
        isPeriodic && existing.serviceStartIso
          ? dateCell(`F${r}`, existing.serviceStartIso, serviceDateStyle)
          : strCell(`F${r}`, '', serviceDateStyle),
        isPeriodic && existing.serviceEndIso
          ? dateCell(`G${r}`, existing.serviceEndIso, serviceDateStyle)
          : strCell(`G${r}`, '', serviceDateStyle),
        strCell(`H${r}`, existing.processingStatus, procStyle),
      ].join('')}</row>`)
    })

    // 2. Blank editable rows with Work Package Name dropdown in Col B
    //    Col A (Billing Item), Col C (Billing Type) & Col H (Processing Status) stay blank until user selects a Work Package Name in Col B
    for (let r = newStartRow; r <= totalRows; r += 1) {
      rowsXml.push(`<row r="${r}" ht="22" customHeight="1">${[
        formulaStrCell(`A${r}`, autoBillingItemFormulaFor(r), 18, ''),
        strCell(`B${r}`, '', 2),
        formulaStrCell(`C${r}`, autoBillingTypeFormulaFor(r), 18, ''),
        strCell(`D${r}`, '', 3),
        strCell(`E${r}`, '', 4),
        strCell(`F${r}`, '', 3),
        strCell(`G${r}`, '', 3),
        formulaStrCell(`H${r}`, newRowProcessingStatusFormula(r), 33, ''),
      ].join('')}</row>`)
    }
  }

  const cfStart = 2
  const cfEnd = Math.max(totalRows, cfStart)
  const fixedMatch = `ISNUMBER(SEARCH("fixed",$C${cfStart}))`
  const tmMatch = `OR(ISNUMBER(SEARCH("t&m",$C${cfStart})),ISNUMBER(SEARCH("time",$C${cfStart})))`
  const periodicMatch = `ISNUMBER(SEARCH("periodic",$C${cfStart}))`
  const usageMatch = `ISNUMBER(SEARCH("usage",$C${cfStart}))`
  const notProcessedGuard = `TRIM(UPPER($H${cfStart}))<>"E",TRIM(UPPER($H${cfStart}))<>"C",ISERR(SEARCH("invoiced",$H${cfStart})),ISERR(SEARCH("requested",$H${cfStart})),ISERR(SEARCH("complete",$H${cfStart}))`
  const guard = (expr: string) => escapeXml(
    includeResults
      ? `AND($J${cfStart}<>"Success",${notProcessedGuard},${expr})`
      : `AND(${notProcessedGuard},${expr})`,
  )
  const cumulativeAmtForItem = `SUMIF($A$2:$A$${cfEnd},$A${cfStart},$E$2:$E$${cfEnd})`
  const openOrNewGuard = `OR($H${cfStart}="Open",$H${cfStart}="New")`
  const fixedOrPeriodicPrefix = `OR(LEFT($C${cfStart},5)="Fixed",LEFT($C${cfStart},8)="Periodic")`
  const dupDateExpr = `AND(ISNUMBER($D${cfStart}),OR(AND(TRIM($A${cfStart})<>"",COUNTIFS($A$2:$A$${cfEnd},$A${cfStart},$D$2:$D$${cfEnd},$D${cfStart})>1),AND(TRIM($B${cfStart})<>"",COUNTIFS($B$2:$B$${cfEnd},$B${cfStart},$D$2:$D$${cfEnd},$D${cfStart})>1)))`
  const cumulativeCfRules = !includeResults
    ? `
    <cfRule type="expression" dxfId="0" priority="14" stopIfTrue="1"><formula>${escapeXml(`AND(${openOrNewGuard},${fixedOrPeriodicPrefix},ISNUMBER(E${cfStart}),E${cfStart}>0,${cumulativeAmtForItem}>${billableLimitExprFor(cfStart)}+0.01)`)}</formula></cfRule>
    <cfRule type="expression" dxfId="1" priority="15" stopIfTrue="1"><formula>${escapeXml(`AND(${openOrNewGuard},${fixedOrPeriodicPrefix},ISNUMBER(E${cfStart}),E${cfStart}>0,${cumulativeAmtForItem}<${billableLimitExprFor(cfStart)}-0.01)`)}</formula></cfRule>`
    : ''

  const conditionalFormattingXml = cfStart <= totalRows ? `
  <conditionalFormatting sqref="A${cfStart}:B${cfEnd}">
    <cfRule type="expression" dxfId="0" priority="2" stopIfTrue="1"><formula>${guard(dupDateExpr)}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="D${cfStart}:D${cfEnd}">
    <cfRule type="expression" dxfId="0" priority="1" stopIfTrue="1"><formula>${guard(dupDateExpr)}</formula></cfRule>
    <cfRule type="expression" dxfId="0" priority="3" stopIfTrue="1"><formula>${guard(`AND(TRIM($A${cfStart})<>"",OR(AND(ISNUMBER(D${cfStart}),OR(D${cfStart}<DATE(2000,1,1),D${cfStart}>DATE(2199,12,31))),AND(NOT(ISNUMBER(D${cfStart})),TRIM(D${cfStart})<>"")))`)}</formula></cfRule>
    <cfRule type="expression" dxfId="3" priority="4" stopIfTrue="1"><formula>${guard(tmMatch)}</formula></cfRule>
    <cfRule type="expression" dxfId="5" priority="5" stopIfTrue="1"><formula>${guard(usageMatch)}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="F${cfStart}:F${cfEnd}">
    <cfRule type="expression" dxfId="0" priority="6" stopIfTrue="1"><formula>${guard(`AND(TRIM($A${cfStart})<>"",${periodicMatch},TRIM(F${cfStart})<>"",OR(NOT(ISNUMBER(F${cfStart})),F${cfStart}<DATE(2000,1,1),F${cfStart}>DATE(2199,12,31)))`)}</formula></cfRule>
    <cfRule type="expression" dxfId="0" priority="7" stopIfTrue="1"><formula>${guard(`AND(TRIM($A${cfStart})<>"",NOT(${periodicMatch}),OR(ISNUMBER(F${cfStart}),TRIM(F${cfStart})<>""))`)}</formula></cfRule>
    <cfRule type="expression" dxfId="6" priority="8" stopIfTrue="1"><formula>${guard(`AND(TRIM($A${cfStart})<>"",OR(${fixedMatch},${tmMatch},${usageMatch}))`)}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="G${cfStart}:G${cfEnd}">
    <cfRule type="expression" dxfId="0" priority="9" stopIfTrue="1"><formula>${guard(`AND(ISNUMBER(F${cfStart}),ISNUMBER(G${cfStart}),G${cfStart}<F${cfStart})`)}</formula></cfRule>
    <cfRule type="expression" dxfId="0" priority="10" stopIfTrue="1"><formula>${guard(`AND(TRIM($A${cfStart})<>"",${periodicMatch},TRIM(G${cfStart})<>"",OR(NOT(ISNUMBER(G${cfStart})),G${cfStart}<DATE(2000,1,1),G${cfStart}>DATE(2199,12,31)))`)}</formula></cfRule>
    <cfRule type="expression" dxfId="0" priority="11" stopIfTrue="1"><formula>${guard(`AND(TRIM($A${cfStart})<>"",NOT(${periodicMatch}),OR(ISNUMBER(G${cfStart}),TRIM(G${cfStart})<>""))`)}</formula></cfRule>
    <cfRule type="expression" dxfId="6" priority="12" stopIfTrue="1"><formula>${guard(`AND(TRIM($A${cfStart})<>"",OR(${fixedMatch},${tmMatch},${usageMatch}))`)}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="E${cfStart}:E${cfEnd}">
    <cfRule type="expression" dxfId="0" priority="13" stopIfTrue="1"><formula>${guard(`AND(TRIM($A${cfStart})<>"",OR(${fixedMatch},${periodicMatch}),TRIM(E${cfStart})<>"",OR(NOT(ISNUMBER(E${cfStart})),E${cfStart}<=0))`)}</formula></cfRule>
    ${cumulativeCfRules}
    <cfRule type="expression" dxfId="0" priority="16" stopIfTrue="1"><formula>${guard(`AND(TRIM($A${cfStart})<>"",OR(${tmMatch},${usageMatch}),OR(ISNUMBER(E${cfStart}),TRIM(E${cfStart})<>""))`)}</formula></cfRule>
    <cfRule type="expression" dxfId="6" priority="17" stopIfTrue="1"><formula>${guard(`AND(TRIM($A${cfStart})<>"",OR(${tmMatch},${usageMatch}))`)}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="D${cfStart}:E${cfEnd}">
    <cfRule type="expression" dxfId="2" priority="18" stopIfTrue="1"><formula>${guard(fixedMatch)}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="D${cfStart}:G${cfEnd}">
    <cfRule type="expression" dxfId="4" priority="19" stopIfTrue="1"><formula>${guard(periodicMatch)}</formula></cfRule>
  </conditionalFormatting>` : ''

  const validations: string[] = []
  const pushRowValidations = (startRow: number, endRow: number, includeBillingItemDropdown = false) => {
    const valRow = startRow
    const colRange = (col: string) => (startRow === endRow ? `${col}${startRow}` : `${col}${startRow}:${col}${endRow}`)
    const vFixedMatch = `ISNUMBER(SEARCH("fixed",$C${valRow}))`
    const vPeriodicMatch = `ISNUMBER(SEARCH("periodic",$C${valRow}))`
    const amountAllowedFormula = includeResults
      ? `AND(TRIM($A${valRow})<>"",OR(${vFixedMatch},${vPeriodicMatch}),ISNUMBER(E${valRow}),E${valRow}>0)`
      : `AND(TRIM($A${valRow})<>"",OR(${vFixedMatch},${vPeriodicMatch}),ISNUMBER(E${valRow}),E${valRow}>0,SUMIF($A$2:$A$${cfEnd},$A${valRow},$E$2:$E$${cfEnd})<=${billableLimitExprFor(valRow)}+0.01)`
    const amountErrorMsg = includeResults
      ? 'Amount (&gt; 0) is only allowed for Fixed Price / Periodic Service.'
      : 'Amount must be &gt; 0 and cumulative total cannot exceed Amount to Be Billed (check Project Work Packages tab).'
    const serviceStartAllowedFormula = `AND(${vPeriodicMatch},ISNUMBER(F${valRow}),F${valRow}>=DATE(2000,1,1),F${valRow}<=DATE(2199,12,31))`
    const serviceEndAllowedFormula = `AND(${vPeriodicMatch},ISNUMBER(G${valRow}),G${valRow}>=DATE(2000,1,1),G${valRow}<=DATE(2199,12,31),IF(ISNUMBER(F${valRow}),G${valRow}>=F${valRow},TRUE))`
    if (includeBillingItemDropdown) {
      validations.push(
        `<dataValidation type="list" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorStyle="stop" errorTitle="Invalid Work Package" error="Select a valid Work Package from the dropdown." sqref="${colRange('B')}"><formula1>BD_WorkPackageNames</formula1></dataValidation>`,
      )
    }
    const dueDateAllowedFormula = `AND(ISNUMBER(D${valRow}),D${valRow}>=36526,D${valRow}<=109574,IF(TRIM($A${valRow})<>"",COUNTIFS($A$2:$A$${cfEnd},$A${valRow},$D$2:$D$${cfEnd},D${valRow})<=1,TRUE),IF(TRIM($B${valRow})<>"",COUNTIFS($B$2:$B$${cfEnd},$B${valRow},$D$2:$D$${cfEnd},D${valRow})<=1,TRUE))`
    validations.push(
      `<dataValidation type="custom" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorStyle="stop" errorTitle="Duplicate or Invalid Date" error="Enter a valid calendar date (DD-MMM-YYYY) that does not already exist for this Billing Item / Work Package." sqref="${colRange('D')}"><formula1>${escapeXml(dueDateAllowedFormula)}</formula1></dataValidation>`,
      `<dataValidation type="custom" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorStyle="stop" errorTitle="Invalid Service Start Date" error="Enter a valid Service Start Date (DD-MMM-YYYY) for Periodic Service rows only." sqref="${colRange('F')}"><formula1>${escapeXml(serviceStartAllowedFormula)}</formula1></dataValidation>`,
      `<dataValidation type="custom" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorStyle="stop" errorTitle="Invalid Service End Date" error="Enter a valid Service End Date (DD-MMM-YYYY, on or after Service Start Date) for Periodic Service rows only." sqref="${colRange('G')}"><formula1>${escapeXml(serviceEndAllowedFormula)}</formula1></dataValidation>`,
      `<dataValidation type="custom" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorStyle="stop" errorTitle="Invalid Amount" error="${amountErrorMsg}" sqref="${colRange('E')}"><formula1>${escapeXml(amountAllowedFormula)}</formula1></dataValidation>`,
    )
  }

  if (includeResults) {
    if (nonSuccessResultRows.length > 0) {
      const editableResultRows = nonSuccessResultRows.filter(r => {
        const proc = resultRows[r - 2]?.processingStatus
        return !isProcessedBillingDueDateStatus(proc)
      })
      const newResultRows = editableResultRows.filter(r => !resultRows[r - 2]?.billingPlanItem)
      const updateResultRows = editableResultRows.filter(r => Boolean(resultRows[r - 2]?.billingPlanItem))
      for (const [s, e] of contiguousRowRuns(newResultRows)) {
        pushRowValidations(s, e, true)
      }
      for (const [s, e] of contiguousRowRuns(updateResultRows)) {
        pushRowValidations(s, e, false)
      }
    }
  } else {
    for (const [s, e] of contiguousRowRuns(existingOpenRows)) {
      pushRowValidations(s, e, false)
    }
    if (newStartRow <= totalRows) {
      pushRowValidations(newStartRow, totalRows, true)
    }
  }
  const dataValidationsXml = validations.length
    ? `<dataValidations count="${validations.length}">${validations.join('')}</dataValidations>`
    : ''
  const activeEditRow = includeResults
    ? (nonSuccessResultRows[0] ?? 2)
    : newStartRow

  return {
    totalRows,
    xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:${dimLastCol}${totalRows}"/>
  <sheetViews>
    <sheetView showGridLines="1" tabSelected="1" workbookViewId="0">
      <pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>
      <selection pane="bottomLeft" activeCell="D${activeEditRow}" sqref="D${activeEditRow}"/>
    </sheetView>
  </sheetViews>
  <sheetFormatPr defaultRowHeight="22"/>
  <cols>${colTags}</cols>
  <sheetData>${rowsXml.join('')}</sheetData>
  <sheetProtection sheet="1" objects="1" scenarios="1" formatColumns="0" formatRows="0" sort="0" autoFilter="0"/>
  <autoFilter ref="A1:${lastCol}${totalRows}"/>
  ${conditionalFormattingXml}
  ${dataValidationsXml}
</worksheet>`,
  }
}

function buildWorkbookInternal(input: BillingDueDateTemplateInput, resultRows?: BillingDueDateResultExportRow[]): Uint8Array {
  const billingItems = buildBillingItemLookupEntries(input)
  const wpEntries = buildProjectWorkPackageEntries(input)
  const itemEndRow = Math.max(2, billingItems.length + 1)
  const includeResults = Array.isArray(resultRows)
  const uploadSheet = buildUploadDataSheetXml(billingItems, itemEndRow, input.contracts || [], resultRows)

  const definedNames: string[] = [
    `<definedName name="BD_WorkPackageNames">'Dropdown Values'!$B$2:$B$${itemEndRow}</definedName>`,
    `<definedName name="BD_Items">'Dropdown Values'!$A$2:$A$${itemEndRow}</definedName>`,
    `<definedName name="BD_Limits">'Dropdown Values'!$D$2:$D$${itemEndRow}</definedName>`,
    `<definedName name="BD_Empty">'Dropdown Values'!$F$2:$F$2</definedName>`,
  ]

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
  <Override PartName="/xl/worksheets/sheet5.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`

  const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`

  const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <bookViews><workbookView activeTab="0"/></bookViews>
  <sheets>
    <sheet name="Upload Data" sheetId="1" r:id="rId1"/>
    <sheet name="Legend" sheetId="2" r:id="rId2"/>
    <sheet name="Sample Data" sheetId="3" r:id="rId3"/>
    <sheet name="Project Work Packages" sheetId="4" r:id="rId4"/>
    <sheet name="Dropdown Values" sheetId="5" state="hidden" r:id="rId5"/>
  </sheets>
  <definedNames>${definedNames.join('')}</definedNames>
  <calcPr calcId="191029" fullCalcOnLoad="1" forceFullCalc="1"/>
</workbook>`

  const workbookRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet4.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet5.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`

  const files: Record<string, Uint8Array> = {
    '[Content_Types].xml': encoder.encode(contentTypes),
    '_rels/.rels': encoder.encode(rootRels),
    'xl/workbook.xml': encoder.encode(workbookXml),
    'xl/_rels/workbook.xml.rels': encoder.encode(workbookRels),
    'xl/styles.xml': encoder.encode(buildStylesXml()),
    'xl/worksheets/sheet1.xml': encoder.encode(uploadSheet.xml),
    'xl/worksheets/sheet2.xml': encoder.encode(buildLegendSheetXml(input)),
    'xl/worksheets/sheet3.xml': encoder.encode(buildSampleDataSheetXml(billingItems)),
    'xl/worksheets/sheet4.xml': encoder.encode(buildProjectWorkPackagesSheetXml(wpEntries, input.projectCurrency || 'INR', includeResults ? undefined : uploadSheet.totalRows)),
    'xl/worksheets/sheet5.xml': encoder.encode(buildDropdownValuesSheetXml(billingItems)),
  }

  return zipSync(files, { level: 6 })
}

/** Builds a live project-specific Billing Due Dates Bulk Upload Excel template (.xlsx). */
export function createBillingDueDateTemplateWorkbook(input: BillingDueDateTemplateInput): Uint8Array {
  return buildWorkbookInternal(input)
}

/** Builds a Billing Due Dates Bulk Upload Result Excel (.xlsx) with Billing Plan Item, Status & Reason. */
export function createBillingDueDateResultWorkbook(
  input: BillingDueDateTemplateInput,
  rows: BillingDueDateResultExportRow[],
): Uint8Array {
  return buildWorkbookInternal(input, rows)
}
