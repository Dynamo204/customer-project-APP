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
  billingItemLabel: string
  contractType: string
  billingDueDate: string // YYYY-MM-DD
  itemUsage?: string
  note?: string
  amount: string
  serviceStart: string // YYYY-MM-DD
  serviceEnd: string // YYYY-MM-DD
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
  if (/^\d{4}-\d{2}-\d{2}/.test(text)) return text.slice(0, 10)
  const sapMatch = text.match(/\/Date\((-?\d+)(?:[+-]\d+)?\)\//)
  if (sapMatch) {
    const dt = new Date(Number(sapMatch[1]))
    if (!Number.isNaN(dt.getTime())) {
      return `${dt.getUTCFullYear()}-${String(dt.getUTCMonth() + 1).padStart(2, '0')}-${String(dt.getUTCDate()).padStart(2, '0')}`
    }
  }
  const dmy = text.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/)
  if (dmy) {
    return `${dmy[3]}-${String(Number(dmy[2])).padStart(2, '0')}-${String(Number(dmy[1])).padStart(2, '0')}`
  }
  return text
}

function formatDisplayDate(iso?: string): string {
  const parts = parseIsoDateParts(iso)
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
  return `<c r="${ref}" s="${styleIdx}" t="str"><f>${escapeXml(formula)}</f><v>${escapeXml(cached)}</v></c>`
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

export function formatBillingItemOptionLabel(contract: Pick<BillingContract, 'id' | 'contractType' | 'workPackages'>): string {
  const firstWpId = contract.workPackages?.[0]?.id?.trim()
  if (firstWpId) return firstWpId
  return String(contract.id || '').trim()
}

type ProjectWorkPackageEntry = {
  sno: number
  wpId: string
  wpName: string
  billingItemId: string
  billingType: 'Fixed Price' | 'T&M' | 'Periodic Service' | 'Usage Based' | ''
  amountToBill: number | null
  remainingAmount: number | null
  currency: string
}

function buildProjectWorkPackageEntries(input: BillingDueDateTemplateInput): ProjectWorkPackageEntry[] {
  const entries: ProjectWorkPackageEntry[] = []
  const seenWpIds = new Set<string>()
  let sno = 1

  for (const contract of input.contracts || []) {
    const billingType = normalizeDueDateBillingTypeLabel(contract.contractType)
    const amountToBill = parseNumeric(contract.amountToBill)
    const existingPlanAmount = (contract.dueDates || []).reduce((sum, d) => sum + parseNumeric(d.amount), 0)
    const isFixedOrPeriodic = billingType === 'Fixed Price' || billingType === 'Periodic Service'
    const remainingAmount = isFixedOrPeriodic ? Math.max(0, Number((amountToBill - existingPlanAmount).toFixed(2))) : null
    const currency = contract.currency || input.projectCurrency || 'INR'

    if (contract.workPackages && contract.workPackages.length > 0) {
      for (const wp of contract.workPackages) {
        const wpId = (wp.id || contract.id || '').trim()
        if (!wpId || seenWpIds.has(wpId.toUpperCase())) continue
        seenWpIds.add(wpId.toUpperCase())
        entries.push({
          sno: sno++,
          wpId,
          wpName: (wp.name || '').trim() || wpId,
          billingItemId: contract.id,
          billingType,
          amountToBill,
          remainingAmount,
          currency,
        })
      }
    } else {
      const fallbackId = String(contract.id || '').trim()
      if (fallbackId && !seenWpIds.has(fallbackId.toUpperCase())) {
        seenWpIds.add(fallbackId.toUpperCase())
        entries.push({
          sno: sno++,
          wpId: fallbackId,
          wpName: `Billing Item ${fallbackId}`,
          billingItemId: contract.id,
          billingType,
          amountToBill,
          remainingAmount,
          currency,
        })
      }
    }
  }

  // Also append any project work packages not yet assigned to a billing item so Project Work Packages sheet is complete
  for (const wp of input.workPackages || []) {
    const wpId = (wp.id || '').trim()
    if (!wpId || seenWpIds.has(wpId.toUpperCase())) continue
    seenWpIds.add(wpId.toUpperCase())
    entries.push({
      sno: sno++,
      wpId,
      wpName: (wp.name || '').trim() || wpId,
      billingItemId: '',
      billingType: '',
      amountToBill: null,
      remainingAmount: null,
      currency: input.projectCurrency || 'INR',
    })
  }

  return entries
}

const UPLOAD_HEADERS: Array<{ label: string; width: number }> = [
  { label: 'Work Package ID', width: 28 },
  { label: 'Billing Type', width: 22 },
  { label: 'Date', width: 20 },
  { label: 'Amount', width: 18 },
  { label: 'Service Start Date', width: 24 },
  { label: 'Service End Date', width: 24 },
]

const RESULT_EXTRA_HEADERS: Array<{ label: string; width: number }> = [
  { label: 'Billing Plan Item', width: 22 },
  { label: 'Status', width: 16 },
  { label: 'Reason', width: 50 },
]

function buildStylesXml(): string {
  // Style indices:
  // 0: default
  // 1: dark navy header (#17365D, white bold, wrapped, centered, LOCKED)
  // 2: normal input cell (thin border, UNLOCKED)
  // 3: date input cell (dd-mmm-yyyy / dd-mm-yyyy, thin border, right aligned, UNLOCKED)
  // 4: amount input cell (#,##0.00, thin border, right aligned, UNLOCKED)
  // 5: title banner (navy fill, 13pt bold white)
  // 6: subtitle note (soft blue-gray fill, italic)
  // 7: legend section header (navy fill, white bold)
  // 8: legend body (wrapped, thin border)
  // 9: Fixed Price sample fill (soft peach #FCE4D6)
  // 10: T&M sample fill (soft blue #DDEBF7)
  // 11: Periodic Service sample fill (soft green #E2F0D9)
  // 12: Usage Based sample fill (soft yellow #FFF2CC)
  // 13: Red warning swatch (#FFC7CE, bold #9C0006)
  // 14: Amber warning swatch (#FEF3C7, bold #92400E)
  // 15: Status Success (soft green bold, LOCKED)
  // 16: Status Failed (soft red bold, LOCKED)
  // 17: Status Unknown (soft amber bold, LOCKED)
  // 18: Auto-filled locked cell (light white #F7F7F7, LOCKED / non-editable)
  // 19: Sample date cell (dd-mmm-yyyy + Fixed peach #FCE4D6)
  // 20: Sample date cell (dd-mmm-yyyy + T&M blue #DDEBF7)
  // 21: Sample date cell (dd-mmm-yyyy + Periodic green #E2F0D9)
  // 22: Sample date cell (dd-mmm-yyyy + Usage yellow #FFF2CC)
  // 23: Sample amount cell (#,##0.00 + Fixed peach #FCE4D6)
  // 24: Sample amount cell (#,##0.00 + Periodic green #E2F0D9)
  // 25: Light white disabled / non-editable cell (#F7F7F7, muted text, LOCKED)
  // 26: Success locked text cell (#DCFCE7, dark green text, LOCKED)
  // 27: Success locked date cell (dd-mm-yyyy, #DCFCE7, dark green text, LOCKED)
  // 28: Success locked amount cell (#,##0.00, #DCFCE7, dark green text, LOCKED)
  // 29: Locked read-only result metadata cell (#F7F7F7, LOCKED)
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="3">
    <numFmt numFmtId="164" formatCode="dd-mmm-yyyy"/>
    <numFmt numFmtId="165" formatCode="#,##0.00"/>
    <numFmt numFmtId="166" formatCode="dd-mmm-yyyy"/>
  </numFmts>
  <fonts count="9">
    <font><sz val="11"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="13"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><i/><sz val="10"/><color rgb="FF334155"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF166534"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF9C0006"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF92400E"/><name val="Calibri"/></font>
    <font><sz val="11"/><color rgb="FF1E293B"/><name val="Calibri"/></font>
    <font><sz val="11"/><color rgb="FF64748B"/><name val="Calibri"/></font>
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
    <fill><patternFill patternType="solid"><fgColor rgb="FFF7F7F7"/></patternFill></fill>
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
  <cellXfs count="32">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="0"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="0"/></xf>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="0"/></xf>
    <xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="3" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="1" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="9" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="6" fillId="10" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="4" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="5" fillId="9" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="6" fillId="10" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="center" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="7" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <xf numFmtId="166" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="166" fontId="0" fillId="6" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="166" fontId="0" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="166" fontId="0" fillId="8" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="12" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="4" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <xf numFmtId="164" fontId="4" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="165" fontId="4" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="11" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment vertical="center" wrapText="1"/><protection locked="1"/></xf>
    <xf numFmtId="164" fontId="7" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="1"/></xf>
    <xf numFmtId="165" fontId="7" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1"><alignment horizontal="right" vertical="center"/><protection locked="1"/></xf>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
  <dxfs count="7">
    <!-- dxfId 0: RED Error Warning -->
    <dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>
    <!-- dxfId 1: AMBER Required Field Warning -->
    <dxf><font><b/><color rgb="FF92400E"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/><bgColor rgb="FFFEF3C7"/></patternFill></fill></dxf>
    <!-- dxfId 2: Fixed Price Ultra-Light Peach (#FDF3EE) -->
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFDF3EE"/><bgColor rgb="FFFDF3EE"/></patternFill></fill></dxf>
    <!-- dxfId 3: T&M Ultra-Light Blue (#EEF5FC) -->
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFEEF5FC"/><bgColor rgb="FFEEF5FC"/></patternFill></fill></dxf>
    <!-- dxfId 4: Periodic Service Ultra-Light Green (#EFF6EC) -->
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFEFF6EC"/><bgColor rgb="FFEFF6EC"/></patternFill></fill></dxf>
    <!-- dxfId 5: Usage Based Ultra-Light Yellow (#FDF8E7) -->
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFDF8E7"/><bgColor rgb="FFFDF8E7"/></patternFill></fill></dxf>
    <!-- dxfId 6: Light White Disabled / Non-Editable (#F7F7F7 - ~3% grey) -->
    <dxf><font><color rgb="FF64748B"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFF7F7F7"/><bgColor rgb="FFF7F7F7"/></patternFill></fill></dxf>
  </dxfs>
</styleSheet>`
}

function buildLegendSheetXml(input: BillingDueDateTemplateInput): string {
  const startDisp = formatDisplayDate(input.projectStartDate)
  const endDisp = formatDisplayDate(input.projectEndDate)
  const colAWidth = 22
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
      a: 'Work Package ID',
      b: 'Work Package ID from Project Work Packages',
      c: 'Existing SAP due dates are pre-loaded as locked rows at the top of Upload Data (skipped automatically on upload). Below them, one starter row per assigned Work Package is pre-filled, followed by extra blank rows with a Work Package ID dropdown so you can add multiple due dates per Work Package. Billing Type auto-fills automatically.',
      styleAB: 8,
    },
    {
      r: 4,
      a: 'Billing Type',
      b: 'Fixed Price',
      c: 'Date (enter in DD-MMM-YYYY format, e.g. 25-Dec-2026, or YYYY-MM-DD) and Amount (numeric-only > 0) are editable. Service Start Date and Service End Date are grayed out and non-editable.',
      styleAB: 9,
    },
    {
      r: 5,
      a: 'Billing Type',
      b: 'T&M',
      c: 'Date field is editable (enter in DD-MMM-YYYY format, e.g. 25-Dec-2026, or YYYY-MM-DD). Amount, Service Start Date, and Service End Date are grayed out and non-editable.',
      styleAB: 10,
    },
    {
      r: 6,
      a: 'Billing Type',
      b: 'Periodic Service',
      c: 'Date, Service Start Date, and Service End Date (DD-MMM-YYYY, e.g. 25-Dec-2026, or YYYY-MM-DD) and Amount (numeric > 0) are all editable and required.',
      styleAB: 11,
    },
    {
      r: 7,
      a: 'Billing Type',
      b: 'Usage Based',
      c: 'Date field is editable (enter in DD-MMM-YYYY format, e.g. 25-Dec-2026, or YYYY-MM-DD). Amount, Service Start Date, and Service End Date are grayed out and non-editable.',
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
  <dimension ref="A1:C7"/>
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

function buildProjectWorkPackagesSheetXml(entries: ProjectWorkPackageEntry[], projectCurrency: string): string {
  const cols = [
    { label: 'S.No', width: 10 },
    { label: 'WP ID', width: 24 },
    { label: 'WP Name', width: 38 },
    { label: 'Billing Item', width: 18 },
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
    rows.push(`<row r="${r}" ht="22" customHeight="1">${[
      numCell(`A${r}`, entry.sno, 2),
      strCell(`B${r}`, entry.wpId, 2),
      strCell(`C${r}`, entry.wpName, 2),
      strCell(`D${r}`, entry.billingItemId || '—', 2),
      strCell(`E${r}`, billingTypeText, 2),
      entry.amountToBill !== null ? numCell(`F${r}`, entry.amountToBill, 4) : strCell(`F${r}`, '', 2),
      entry.remainingAmount !== null ? numCell(`G${r}`, entry.remainingAmount, 4) : strCell(`G${r}`, '', 2),
      strCell(`H${r}`, entry.currency || projectCurrency, 2),
    ].join('')}</row>`)
  })

  if (!entries.length) {
    rows.push(`<row r="2" ht="22" customHeight="1">${[
      numCell('A2', 1, 2),
      strCell('B2', '(No Work Packages found)', 2),
      strCell('C2', '', 2),
      strCell('D2', '', 2),
      strCell('E2', '', 2),
      strCell('F2', '', 4),
      strCell('G2', '', 4),
      strCell('H2', projectCurrency, 2),
    ].join('')}</row>`)
  }

  const colTags = cols.map((c, i) => `<col min="${i + 1}" max="${i + 1}" width="${c.width}" customWidth="1"/>`).join('')
  const lastRow = Math.max(2, entries.length + 1)
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:H${lastRow}"/>
  <sheetViews><sheetView showGridLines="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A1" sqref="A1"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="22"/>
  <cols>${colTags}</cols>
  <sheetData>${rows.join('')}</sheetData>
  <autoFilter ref="A1:H${lastRow}"/>
</worksheet>`
}

function buildSampleDataSheetXml(entries: ProjectWorkPackageEntry[]): string {
  const findEntry = (type: ProjectWorkPackageEntry['billingType']) => entries.find(e => e.billingType === type)
  const fixedWp = findEntry('Fixed Price')?.wpId || '2'
  const tmWp = findEntry('T&M')?.wpId || '1'
  const periodicWp = findEntry('Periodic Service')?.wpId || '3'
  const usageWp = findEntry('Usage Based')?.wpId || '4'

  const headerCells = UPLOAD_HEADERS.map((h, i) => strCell(`${colLetter(i)}1`, h.label, 1)).join('')
  const colTags = UPLOAD_HEADERS.map((h, i) => `<col min="${i + 1}" max="${i + 1}" width="${h.width}" customWidth="1"/>`).join('')

  const sampleRowsSpec: Array<{
    wp: string
    bType: 'Fixed Price' | 'T&M' | 'Periodic Service' | 'Usage Based'
    date: string
    amount: number | null
    start: string
    end: string
  }> = [
    // 1 sample row for each of the 4 Billing Types
    { wp: fixedWp, bType: 'Fixed Price', date: '2026-11-01', amount: 100000, start: '', end: '' },
    { wp: tmWp, bType: 'T&M', date: '2026-11-01', amount: null, start: '', end: '' },
    { wp: periodicWp, bType: 'Periodic Service', date: '2026-11-01', amount: 200000, start: '2026-10-01', end: '2026-10-30' },
    { wp: usageWp, bType: 'Usage Based', date: '2026-11-01', amount: null, start: '', end: '' },
  ]

  const rows: string[] = [`<row r="1" ht="30" customHeight="1">${headerCells}</row>`]

  sampleRowsSpec.forEach((item, idx) => {
    const r = idx + 2
    const dateStyle = item.bType === 'Fixed Price' ? 19 : item.bType === 'T&M' ? 20 : item.bType === 'Periodic Service' ? 21 : 22
    const amountCell = item.amount !== null
      ? numCell(`D${r}`, item.amount, item.bType === 'Fixed Price' ? 23 : 24)
      : strCell(`D${r}`, '', 25)
    const startCell = item.bType === 'Periodic Service' ? dateCell(`E${r}`, item.start, 21) : strCell(`E${r}`, '', 25)
    const endCell = item.bType === 'Periodic Service' ? dateCell(`F${r}`, item.end, 21) : strCell(`F${r}`, '', 25)
    rows.push(`<row r="${r}" ht="22" customHeight="1">${[
      strCell(`A${r}`, item.wp, 18),
      strCell(`B${r}`, item.bType, 18),
      dateCell(`C${r}`, item.date, dateStyle),
      amountCell,
      startCell,
      endCell,
    ].join('')}</row>`)
  })

  const lastRow = sampleRowsSpec.length + 1
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:F${lastRow}"/>
  <sheetViews><sheetView showGridLines="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A1" sqref="A1"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="22"/>
  <cols>${colTags}</cols>
  <sheetData>${rows.join('')}</sheetData>
  <autoFilter ref="A1:F${lastRow}"/>
</worksheet>`
}

function buildDropdownValuesSheetXml(wpIds: string[]): string {
  const itemList = wpIds.length ? wpIds : ['(No Billing Work Packages found in SAP)']
  const maxRows = Math.max(itemList.length, 1)

  const headers = [
    'Work Package IDs',
    'Not Applicable',
  ]
  const rows: string[] = [
    `<row r="1" ht="22" customHeight="1">${headers.map((h, i) => strCell(`${colLetter(i)}1`, h, 1)).join('')}</row>`,
  ]

  for (let i = 0; i < maxRows; i += 1) {
    const r = i + 2
    const cells: string[] = []
    if (itemList[i] !== undefined) cells.push(strCell(`A${r}`, itemList[i], 2))
    rows.push(`<row r="${r}">${cells.join('')}</row>`)
  }

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:B${maxRows + 1}"/>
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="18"/>
  <cols>
    <col min="1" max="1" width="32" customWidth="1"/>
    <col min="2" max="2" width="16" customWidth="1"/>
  </cols>
  <sheetData>${rows.join('')}</sheetData>
</worksheet>`
}

function buildUploadDataSheetXml(
  entries: ProjectWorkPackageEntry[],
  refLastRow: number,
  contracts: BillingContract[],
  resultRows?: BillingDueDateResultExportRow[],
): string {
  const includeResults = Array.isArray(resultRows)
  const headers = includeResults ? [...UPLOAD_HEADERS, ...RESULT_EXTRA_HEADERS] : [...UPLOAD_HEADERS]
  const lastCol = colLetter(headers.length - 1)
  const assignedEntries = entries.filter(e => e.billingItemId && e.billingType)
  const existingDueRows: Array<{
    wpId: string
    billingType: 'Fixed Price' | 'T&M' | 'Periodic Service' | 'Usage Based'
    dateIso: string
    amount: number | null
    serviceStartIso: string
    serviceEndIso: string
  }> = []
  if (!includeResults) {
    for (const contract of contracts || []) {
      const wpId = formatBillingItemOptionLabel(contract)
      const billingType = normalizeDueDateBillingTypeLabel(contract.contractType)
      const isFixedOrPeriodic = billingType === 'Fixed Price' || billingType === 'Periodic Service'
      const isPeriodic = billingType === 'Periodic Service'
      for (const due of contract.dueDates || []) {
        const dateIso = normalizeSapDateToIso(due.date)
        if (!dateIso) continue
        const amt = isFixedOrPeriodic && String(due.amount || '').trim() ? parseNumeric(due.amount) : null
        existingDueRows.push({
          wpId,
          billingType,
          dateIso,
          amount: amt !== null && amt > 0 ? amt : null,
          serviceStartIso: isPeriodic ? normalizeSapDateToIso(due.serviceStart) : '',
          serviceEndIso: isPeriodic ? normalizeSapDateToIso(due.serviceEnd) : '',
        })
      }
    }
  }
  const newStartRow = includeResults ? 2 : existingDueRows.length + 2
  const extraBlankStartRow = includeResults ? resultRows.length + 2 : newStartRow + assignedEntries.length
  const totalRows = includeResults
    ? Math.max(resultRows.length + 1, 2)
    : Math.max(existingDueRows.length + assignedEntries.length + 101, 2)

  const colTags = headers.map((h, i) => `<col min="${i + 1}" max="${i + 1}" width="${h.width}" customWidth="1"/>`).join('')
  const headerCells = headers.map((h, i) => strCell(`${colLetter(i)}1`, h.label, 1)).join('')

  // Auto-lookup Billing Type from 'Project Work Packages' whether Col A has WP ID (Col B), S.No (Col A), or Billing Item ID (Col D)
  const autoBillingTypeFormulaFor = (r: number) =>
    `IF(TRIM($A${r})="","",IFERROR(INDEX('Project Work Packages'!$E$2:$E$${refLastRow},MATCH(TRIM($A${r}),'Project Work Packages'!$B$2:$B$${refLastRow},0)),IFERROR(INDEX('Project Work Packages'!$E$2:$E$${refLastRow},MATCH($A${r},'Project Work Packages'!$A$2:$A$${refLastRow},0)),IFERROR(INDEX('Project Work Packages'!$E$2:$E$${refLastRow},MATCH(TRIM($A${r}),'Project Work Packages'!$D$2:$D$${refLastRow},0)),""))))`

  const rowsXml: string[] = [`<row r="1" ht="30" customHeight="1">${headerCells}</row>`]

  if (includeResults) {
    resultRows.forEach((row, idx) => {
      const r = idx + 2
      const statusLower = (row.status || '').trim().toLowerCase()
      const isSuccess = statusLower === 'success'
      const statusStyle = isSuccess ? 15 : statusLower === 'failed' ? 16 : statusLower ? 17 : 29
      const normType = row.contractType ? normalizeDueDateBillingTypeLabel(row.contractType) : ''
      const isFixedOrPeriodic = normType === 'Fixed Price' || normType === 'Periodic Service'
      const isPeriodic = normType === 'Periodic Service'
      const wpStyle = isSuccess ? 26 : 18
      const dateStyle = isSuccess ? 27 : 3
      const amountStyle = isSuccess ? 28 : (isFixedOrPeriodic ? 4 : 25)
      const serviceDateStyle = isSuccess ? 27 : (isPeriodic ? 3 : 25)
      const metaStyle = isSuccess ? 26 : 29
      const parsedAmount = row.amount.trim() ? parseNumeric(row.amount) : null
      rowsXml.push(`<row r="${r}" ht="22" customHeight="1">${[
        strCell(`A${r}`, row.billingItemLabel, wpStyle),
        isSuccess
          ? strCell(`B${r}`, normType, 26)
          : formulaStrCell(`B${r}`, autoBillingTypeFormulaFor(r), 18, normType),
        dateCell(`C${r}`, row.billingDueDate, dateStyle),
        parsedAmount !== null && parsedAmount > 0 ? numCell(`D${r}`, parsedAmount, amountStyle) : strCell(`D${r}`, '', amountStyle),
        dateCell(`E${r}`, row.serviceStart, serviceDateStyle),
        dateCell(`F${r}`, row.serviceEnd, serviceDateStyle),
        strCell(`G${r}`, row.billingPlanItem || '', metaStyle),
        strCell(`H${r}`, row.status || '', statusStyle),
        strCell(`I${r}`, row.reason || '', metaStyle),
      ].join('')}</row>`)
    })
  } else {
    // 1. Pre-load existing SAP Billing Due Dates as locked (read-only) rows at the top
    existingDueRows.forEach((existing, idx) => {
      const r = idx + 2
      const isFixedOrPeriodic = existing.billingType === 'Fixed Price' || existing.billingType === 'Periodic Service'
      const isPeriodic = existing.billingType === 'Periodic Service'
      rowsXml.push(`<row r="${r}" ht="22" customHeight="1">${[
        strCell(`A${r}`, existing.wpId, 18),
        strCell(`B${r}`, existing.billingType, 18),
        dateCell(`C${r}`, existing.dateIso, 30),
        isFixedOrPeriodic && existing.amount !== null
          ? numCell(`D${r}`, existing.amount, 31)
          : strCell(`D${r}`, '', 25),
        isPeriodic && existing.serviceStartIso
          ? dateCell(`E${r}`, existing.serviceStartIso, 30)
          : strCell(`E${r}`, '', 25),
        isPeriodic && existing.serviceEndIso
          ? dateCell(`F${r}`, existing.serviceEndIso, 30)
          : strCell(`F${r}`, '', 25),
      ].join('')}</row>`)
    })

    // 2. Editable starter rows (1 per assigned WP) + 100 extra blank rows with WP ID dropdown so users can add multiple due dates per WP
    for (let r = newStartRow; r <= totalRows; r += 1) {
      const defaultEntry = assignedEntries[r - newStartRow]
      const isStarterRow = Boolean(defaultEntry)
      const defaultWpId = defaultEntry ? defaultEntry.wpId : ''
      const defaultBillingType = defaultEntry ? defaultEntry.billingType : ''
      const isFixedOrPeriodic = defaultBillingType === 'Fixed Price' || defaultBillingType === 'Periodic Service'
      const isPeriodic = defaultBillingType === 'Periodic Service'
      const wpCellStyle = isStarterRow ? 18 : 2
      const dateCellStyle = 3
      const amountCellStyle = isStarterRow ? (isFixedOrPeriodic ? 4 : 25) : 4
      const serviceDateCellStyle = isStarterRow ? (isPeriodic ? 3 : 25) : 3
      rowsXml.push(`<row r="${r}" ht="22" customHeight="1">${[
        strCell(`A${r}`, defaultWpId, wpCellStyle),
        formulaStrCell(`B${r}`, autoBillingTypeFormulaFor(r), 18, defaultBillingType),
        strCell(`C${r}`, '', dateCellStyle),
        strCell(`D${r}`, '', amountCellStyle),
        strCell(`E${r}`, '', serviceDateCellStyle),
        strCell(`F${r}`, '', serviceDateCellStyle),
      ].join('')}</row>`)
    }
  }

  const cfStart = newStartRow
  const cfEnd = Math.max(totalRows, cfStart)
  const fixedMatch = `ISNUMBER(SEARCH("fixed",$B${cfStart}))`
  const tmMatch = `OR(ISNUMBER(SEARCH("t&m",$B${cfStart})),ISNUMBER(SEARCH("time",$B${cfStart})))`
  const periodicMatch = `ISNUMBER(SEARCH("periodic",$B${cfStart}))`
  const usageMatch = `ISNUMBER(SEARCH("usage",$B${cfStart}))`
  const guard = (expr: string) => escapeXml(includeResults ? `AND($H${cfStart}<>"Success",${expr})` : expr)

  const conditionalFormattingXml = cfStart <= totalRows ? `
  <conditionalFormatting sqref="F${cfStart}:F${cfEnd}">
    <cfRule type="expression" dxfId="0" priority="1" stopIfTrue="1"><formula>${guard(`AND(ISNUMBER(E${cfStart}),ISNUMBER(F${cfStart}),F${cfStart}<E${cfStart})`)}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="D${cfStart}:D${cfEnd}">
    <cfRule type="expression" dxfId="0" priority="2" stopIfTrue="1"><formula>${guard(`AND(TRIM($A${cfStart})<>"",OR(${fixedMatch},${periodicMatch}),TRIM(D${cfStart})<>"",OR(NOT(ISNUMBER(D${cfStart})),D${cfStart}<=0))`)}</formula></cfRule>
    <cfRule type="expression" dxfId="0" priority="3" stopIfTrue="1"><formula>${guard(`AND(TRIM($A${cfStart})<>"",OR(${tmMatch},${usageMatch}),OR(ISNUMBER(D${cfStart}),TRIM(D${cfStart})<>""))`)}</formula></cfRule>
    <cfRule type="expression" dxfId="6" priority="4" stopIfTrue="1"><formula>${guard(`AND(TRIM($A${cfStart})<>"",OR(${tmMatch},${usageMatch}))`)}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="E${cfStart}:F${cfEnd}">
    <cfRule type="expression" dxfId="0" priority="5" stopIfTrue="1"><formula>${guard(`AND(TRIM($A${cfStart})<>"",NOT(${periodicMatch}),OR(ISNUMBER(E${cfStart}),TRIM(E${cfStart})<>"",ISNUMBER(F${cfStart}),TRIM(F${cfStart})<>""))`)}</formula></cfRule>
    <cfRule type="expression" dxfId="6" priority="6" stopIfTrue="1"><formula>${guard(`AND(TRIM($A${cfStart})<>"",OR(${fixedMatch},${tmMatch},${usageMatch}))`)}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="C${cfStart}:D${cfEnd}">
    <cfRule type="expression" dxfId="2" priority="7" stopIfTrue="1"><formula>${guard(fixedMatch)}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="C${cfStart}:C${cfEnd}">
    <cfRule type="expression" dxfId="3" priority="8" stopIfTrue="1"><formula>${guard(tmMatch)}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="C${cfStart}:F${cfEnd}">
    <cfRule type="expression" dxfId="4" priority="9" stopIfTrue="1"><formula>${guard(periodicMatch)}</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="C${cfStart}:C${cfEnd}">
    <cfRule type="expression" dxfId="5" priority="10" stopIfTrue="1"><formula>${guard(usageMatch)}</formula></cfRule>
  </conditionalFormatting>` : ''

  const amountAllowedFormula = `AND(OR(${fixedMatch},${periodicMatch}),ISNUMBER(D${cfStart}),D${cfStart}>0)`
  const serviceStartAllowedFormula = `AND(${periodicMatch},ISNUMBER(E${cfStart}),E${cfStart}>DATE(2000,1,1))`
  const serviceEndAllowedFormula = `AND(${periodicMatch},ISNUMBER(F${cfStart}),F${cfStart}>DATE(2000,1,1),IF(ISNUMBER(E${cfStart}),F${cfStart}>=E${cfStart},TRUE))`

  const validations: string[] = []
  if (!includeResults && extraBlankStartRow <= totalRows) {
    validations.push(`<dataValidation type="list" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorStyle="stop" errorTitle="Invalid Work Package ID" error="Select a valid assigned Work Package ID from the dropdown." sqref="A${extraBlankStartRow}:A${totalRows}"><formula1>BD_WorkPackages</formula1></dataValidation>`)
  }
  if (cfStart <= totalRows) {
    validations.push(
      `<dataValidation type="date" operator="greaterThan" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorStyle="stop" errorTitle="Invalid Date" error="Enter a valid date (DD-MMM-YYYY, e.g. 25-Dec-2026, or YYYY-MM-DD)." sqref="C${cfStart}:C${totalRows}"><formula1>DATE(2000,1,1)</formula1></dataValidation>`,
      `<dataValidation type="custom" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorStyle="stop" errorTitle="Invalid Service Start Date" error="Enter a valid Service Start Date (DD-MMM-YYYY, e.g. 01-Dec-2026) for Periodic Service rows only." sqref="E${cfStart}:E${totalRows}"><formula1>${escapeXml(serviceStartAllowedFormula)}</formula1></dataValidation>`,
      `<dataValidation type="custom" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorStyle="stop" errorTitle="Invalid Service End Date" error="Enter a valid Service End Date (DD-MMM-YYYY, on or after Service Start Date) for Periodic Service rows only." sqref="F${cfStart}:F${totalRows}"><formula1>${escapeXml(serviceEndAllowedFormula)}</formula1></dataValidation>`,
      `<dataValidation type="custom" allowBlank="1" showInputMessage="0" showErrorMessage="1" errorStyle="stop" errorTitle="Amount Not Allowed / Invalid" error="Amount (numeric &gt; 0) is allowed ONLY for Fixed Price and Periodic Service rows. Leave blank for T&amp;M and Usage Based." sqref="D${cfStart}:D${totalRows}"><formula1>${escapeXml(amountAllowedFormula)}</formula1></dataValidation>`,
    )
  }
  const dataValidationsXml = validations.length
    ? `<dataValidations count="${validations.length}">${validations.join('')}</dataValidations>`
    : ''

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:${lastCol}${totalRows}"/>
  <sheetViews>
    <sheetView showGridLines="1" tabSelected="1" workbookViewId="0">
      <pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>
      <selection pane="bottomLeft" activeCell="C${cfStart}" sqref="C${cfStart}"/>
    </sheetView>
  </sheetViews>
  <sheetFormatPr defaultRowHeight="22"/>
  <cols>${colTags}</cols>
  <sheetData>${rowsXml.join('')}</sheetData>
  <sheetProtection sheet="1" objects="1" scenarios="1" formatColumns="0" formatRows="0" sort="0" autoFilter="0"/>
  <autoFilter ref="A1:${lastCol}${totalRows}"/>
  ${conditionalFormattingXml}
  ${dataValidationsXml}
</worksheet>`
}

function buildWorkbookInternal(input: BillingDueDateTemplateInput, resultRows?: BillingDueDateResultExportRow[]): Uint8Array {
  const entries = buildProjectWorkPackageEntries(input)
  const assignedWpIds = entries.filter(e => e.billingItemId && e.billingType).map(e => e.wpId)
  const wpDropdownValues = assignedWpIds.length ? assignedWpIds : entries.map(e => e.wpId)
  const wpEndRow = Math.max(2, wpDropdownValues.length + 1)
  const refLastRow = Math.max(2, entries.length + 1)

  const definedNames: string[] = [
    `<definedName name="BD_WorkPackages">'Dropdown Values'!$A$2:$A$${wpEndRow}</definedName>`,
    `<definedName name="BD_Empty">'Dropdown Values'!$B$2:$B$2</definedName>`,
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

  // Exact 4 visible tabs matching manager template: Upload Data, Legend, Sample Data, Project Work Packages (+ hidden Dropdown Values)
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
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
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
    'xl/worksheets/sheet1.xml': encoder.encode(buildUploadDataSheetXml(entries, refLastRow, input.contracts || [], resultRows)),
    'xl/worksheets/sheet2.xml': encoder.encode(buildLegendSheetXml(input)),
    'xl/worksheets/sheet3.xml': encoder.encode(buildSampleDataSheetXml(entries)),
    'xl/worksheets/sheet4.xml': encoder.encode(buildProjectWorkPackagesSheetXml(entries, input.projectCurrency || 'INR')),
    'xl/worksheets/sheet5.xml': encoder.encode(buildDropdownValuesSheetXml(wpDropdownValues)),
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
