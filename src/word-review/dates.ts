import { poAttr, type PoNode } from '../ream/core/po-helpers'

const DATE = /^(\d{4})-(\d\d)-(\d\d)T(?:[01]\d|2[0-3]):[0-5]\d(:[0-5]\d(?:\.\d+)?)?(Z|[+-]\d\d:\d\d)?$/

/**
 * A date Word can read, or undefined. Some programs write `0-00-00T00:00:00Z`
 * for a comment without a date, and Word may call a file with that damaged.
 */
export const validDate = (value: string | undefined): string | undefined => {
  const match = DATE.exec(value?.trim() ?? '')
  if (match === null) return undefined
  const [text, year, month, day, seconds, zone = ''] = match
  const date = new Date(0)
  date.setUTCFullYear(Number(year), Number(month) - 1, Number(day))
  if (Number(year) === 0 || date.getUTCMonth() !== Number(month) - 1 || date.getUTCDate() !== Number(day)) return undefined
  return seconds === undefined ? `${text.slice(0, text.length - zone.length)}:00${zone}` : text
}

export const dateOf = (node: PoNode | undefined): string | undefined => (node === undefined ? undefined : validDate(poAttr(node, 'date')))
