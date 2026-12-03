export const PROJECT_BILLABLE_HOURS_OPTIONS = Array.from({ length: 9 }, (_, index) => {
  const value = String(8 + index / 2)
  return { value, label: value }
})
