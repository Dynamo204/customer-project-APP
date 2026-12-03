import type { CreateDemandRequest, WorkPackageDemandDetailsResponse } from '../services/projectService'

export type ExchangeRateValue = { rate: number; quotation: 'direct' | 'indirect' }

function numeric(value?: string | number | null) {
  const parsed = Number(value)
  return Number.isFinite(parsed) ? parsed : 0
}

export function teamGroupKey(item: CreateDemandRequest) {
  const localCreateId = item.resourceDemandId?.split('|').find(id => id.startsWith('pending-create-') || id.startsWith('saved-local-')) || ''
  return JSON.stringify([
    item.roleName || item.resourceId,
    item.deliveryServiceOrg || item.deliveryServiceOrgName,
    item.workitem || '',
    item.billingControlCategory?.toLowerCase().includes('non') ? 'Non-Billable' : 'Billable',
    localCreateId,
  ])
}

export function groupTeamRows<T extends CreateDemandRequest>(items: T[]) {
  const groups = new Map<string, T>()
  for (const item of items) {
    const key = teamGroupKey(item)
    const existing = groups.get(key)
    if (!existing) {
      groups.set(key, { ...item, staffedResources: [...(item.staffedResources || [])] })
      continue
    }

    const effort = numeric(existing.effort) + numeric(item.effort)
    const cost = numeric(existing.expenseCost) + numeric(item.expenseCost)
    const revenue = numeric(existing.expenseRevenue) + numeric(item.expenseRevenue)
    const savedCostPerHour = numeric(existing.costPerHour) > 0 ? existing.costPerHour : item.costPerHour
    const savedRevenuePerHour = numeric(existing.revenuePerHour) > 0 ? existing.revenuePerHour : item.revenuePerHour
    const fallbackStaffedEffort = numeric(existing.staffedEffort) + numeric(item.staffedEffort)
    const resources = [...(existing.staffedResources || [])]
    for (const resource of item.staffedResources || []) {
      if (!resources.some(current => (current.id && current.id === resource.id) || (!current.id && current.name === resource.name))) resources.push(resource)
    }

    groups.set(key, {
      ...existing,
      resourceDemandId: [existing.resourceDemandId, item.resourceDemandId].filter(Boolean).join('|') || undefined,
      sapDeleteKeys: [...(existing.sapDeleteKeys || []), ...(item.sapDeleteKeys || [])],
      effort: String(effort),
      expenseCost: String(cost),
      expenseRevenue: String(revenue),
      costPerHour: savedCostPerHour,
      revenuePerHour: effort ? String(revenue / effort) : savedRevenuePerHour,
      staffedEffort: String(resources.length ? resources.reduce((total, resource) => total + numeric(resource.effort), 0) : fallbackStaffedEffort),
      staffedResources: resources,
    })
  }
  return [...groups.values()]
}

export function isBillable(item: CreateDemandRequest) {
  return !item.billingControlCategory?.toLowerCase().includes('non')
}

export function currencyCode(currency?: string) {
  const normalized = String(currency || '').trim().toUpperCase()
  const supported = normalized.match(/\b(USD|INR)\b/)
  return supported?.[1] || normalized.split(' - ').at(-1)?.trim() || normalized
}
export function convertAmount(amount: number, fromCurrency?: string, toCurrency?: string, rates: Record<string, ExchangeRateValue> = {}, projectCurrency = '') {
  const from = currencyCode(fromCurrency)
  const to = currencyCode(toCurrency)
  if (!Number.isFinite(amount) || !from || !to || from === to) return amount
  if (to === projectCurrency) {
    const targetRate = rates[from]
    if (targetRate?.rate > 0) return targetRate.quotation === 'indirect' ? amount / targetRate.rate : amount * targetRate.rate
  }
  if (from === projectCurrency) {
    const targetRate = rates[to]
    if (targetRate?.rate > 0) return targetRate.quotation === 'indirect' ? amount * targetRate.rate : amount / targetRate.rate
  }
  return amount
}

export function convertedMoneyWithRates(amount: number, fromCurrency?: string, toCurrency?: string, rates: Record<string, ExchangeRateValue> = {}, projectCurrency = '') {
  const from = currencyCode(fromCurrency)
  const to = currencyCode(toCurrency)
  const rate = rates[from]
  const converted = from === to || (to === projectCurrency && Number.isFinite(rate?.rate) && rate.rate > 0)
  return { amount: convertAmount(amount, from, to, rates, projectCurrency), currency: converted ? to : from || to }
}

function demandCurrencyTotals(values: Array<{ currency: string; amount: number }>) {
  const totals = new Map<string, number>()
  for (const { amount, currency } of values) {
    totals.set(currency, (totals.get(currency) || 0) + amount)
  }
  return [...totals].map(([currency, amount]) => ({ currency, amount }))
}
export function plannedDemandCost(item: CreateDemandRequest) { const savedCost = numeric(item.expenseCost); return savedCost !== 0 || item.type !== 'team' ? savedCost : numeric(item.costPerHour) * numeric(item.effort) }

export function calculatedMargin(cost?: string, revenue?: string) {
  const costAmount = numeric(cost)
  const revenueAmount = numeric(revenue)
  if (revenueAmount <= 0) return 0
  return ((revenueAmount - costAmount) / revenueAmount) * 100
}

export function summarizeWorkPackageBudget(
  demands: CreateDemandRequest[],
  currency: string,
  serviceBased: boolean,
  serviceDetails: WorkPackageDemandDetailsResponse['serviceDetails'],
  rates: Record<string, ExchangeRateValue>,
) {
  const team = groupTeamRows(demands.filter(item => item.type === 'team')).filter(item => item.summaryContribution !== false)
  const summaryItems = [...team, ...demands.filter(item => item.type !== 'team' && item.summaryContribution !== false)]
  const plannedEffort = team.reduce((total, item) => total + numeric(item.effort), 0)
  const projectCurrency = currencyCode(currency)
  const convert = (amount: number, source?: string) =>
    convertedMoneyWithRates(amount, source || currency, currency, rates, projectCurrency)
  const costTotals = demandCurrencyTotals(summaryItems.map(item => convert(plannedDemandCost(item), item.costCurrency || item.currency)))
  const revenueTotals = serviceBased
    ? (serviceDetails?.revenue != null ? [convert(numeric(serviceDetails.revenue), serviceDetails.currency)] : [])
    : demandCurrencyTotals(summaryItems.filter(isBillable).map(item => convert(numeric(item.expenseRevenue), item.revenueCurrency || item.currency)))
  const margin = costTotals.length === 1 && revenueTotals.length === 1 && costTotals[0].currency === revenueTotals[0].currency
    ? calculatedMargin(String(costTotals[0].amount), String(revenueTotals[0].amount))
    : null
  return { plannedEffort, costTotals, revenueTotals, margin }
}
