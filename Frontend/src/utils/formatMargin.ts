export function formatMargin(value: number, minimumFractionDigits = 0) {
  return `${value.toLocaleString(undefined, { minimumFractionDigits, maximumFractionDigits: 2 })}%`
}
