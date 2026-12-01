import { TOOL_CHANGE_ACTIONS, TOOL_CHANGE_REASONS, type ToolChangeInput, type ToolChangeData, type ToolChangeRecord, type ToolPosition } from '../types'

export const toolChangeCode = (value: string) => value.trim().toUpperCase()

export function sameToolPositionConfig(a: ToolPosition, b: ToolPosition) {
  return a.insert_spec === b.insert_spec && a.holder_spec === b.holder_spec && (a.default_life ?? null) === (b.default_life ?? null)
}

export function toolChangeRegistrationMillis(value?: string | null) {
  return Date.parse((value ?? '').replace(/(\.\d{3})\d+(?=Z|[+-])/, '$1'))
}

export function compareToolChangeHistory(a: ToolChangeRecord, b: ToolChangeRecord) {
  const changeOrder = b.changed_on.localeCompare(a.changed_on)
    || b.changed_time.slice(0, 5).localeCompare(a.changed_time.slice(0, 5))
  if (changeOrder) return changeOrder

  const aTime = toolChangeRegistrationMillis(a.created_at)
  const bTime = toolChangeRegistrationMillis(b.created_at)
  if (!Number.isFinite(aTime)) return Number.isFinite(bTime) ? 1 : b.id.localeCompare(a.id)
  if (!Number.isFinite(bTime)) return -1

  // 保留資料庫時間戳的微秒，避免同一毫秒內的紀錄退回 UUID 排序。
  const micros = (value: string | null | undefined) => (value?.match(/\.(\d+)/)?.[1] ?? '').padEnd(6, '0').slice(3, 6)
  return bTime - aTime || micros(b.created_at).localeCompare(micros(a.created_at)) || b.id.localeCompare(a.id)
}

export function summarizeToolLife(data: ToolChangeData, productCode: string) {
  const keyFor = ({ machine, tool_number, insert_spec }: Pick<ToolPosition, 'machine' | 'tool_number' | 'insert_spec'>) =>
    JSON.stringify([machine, tool_number, toolChangeCode(insert_spec)])
  const groups = new Map<string, {
    machine: string
    tool: string
    insert: string
    total: number
    count: number
    replacedInserts: number
    defaultLife: number | null
  }>()
  for (const record of data.records) {
    if (record.product_code !== productCode) continue
    const key = keyFor(record)
    const group = groups.get(key) ?? {
      machine: record.machine, tool: record.tool_number, insert: toolChangeCode(record.insert_spec),
      total: 0, count: 0, replacedInserts: 0, defaultLife: null,
    }
    group.total += record.piece_count
    group.count += 1
    if (record.change_action === 'insert') group.replacedInserts += 1
    groups.set(key, group)
  }

  for (const position of data.positions) {
    if (position.product_code !== productCode || position.default_life == null) continue
    const group = groups.get(keyFor(position))
    if (group) group.defaultLife = position.default_life
  }

  const compare = new Intl.Collator('zh-TW', { numeric: true }).compare
  return [...groups].map(([key, { total, ...group }]) => ({
    key, ...group, average: Math.round(total / group.count),
  })).sort((a, b) => compare(a.machine, b.machine) || compare(a.tool, b.tool) || compare(a.insert, b.insert))
}

export function toolChangeNow() {
  return new Intl.DateTimeFormat('sv-SE', {
    timeZone: 'Asia/Taipei', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hourCycle: 'h23',
  }).format(new Date()).split(' ')
}

export function formatToolChangeDate(value: string, year: string) {
  const date = value.trim()
  const full = date.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/)
  const short = date.match(/^(\d{1,2})\/(\d{1,2})$/) ?? date.match(/^(\d{2})(\d{2})$/)
  const parts = full?.slice(1) ?? (short && [year, ...short.slice(1)])
  if (!parts) return date
  const [inputYear, month, day] = parts
  const result = `${inputYear}-${month.padStart(2, '0')}-${day.padStart(2, '0')}`
  const parsed = new Date(`${result}T00:00:00Z`)
  return Number.isFinite(parsed.valueOf()) && parsed.toISOString().slice(0, 10) === result ? result : date
}

const toolChangeTimePattern = /^([01]\d|2[0-3]):[0-5]\d$/

export function formatToolChangeTime(value: string) {
  return value.trim().replace(/^(\d{2})(\d{2})$/, '$1:$2')
}

export function parseToolChangeQuickLine(line: string, year: string) {
  // 先定位前四欄與最後的處置代號，中間的原因可以包含空格或加號。
  const fields = line.trim().match(/^((?:[^+＋\s]+(?:\s*[+＋]\s*|\s+)){3}[^+＋\s]+)(?:\s*[+＋]\s*|\s+)([^+＋\s](?:.*?[^+＋\s])?)(?:\s*[+＋]\s*|\s+)([^+＋\s]+)$/)
  if (!fields) throw new Error('請依序輸入刀號、日期、時間、壽命、原因、處置方式')
  const [, entry, reasonText, actionText] = fields
  const [toolNumber, dateText, timeText, piecesText] = entry.split(/\s*[+＋]\s*|\s+/)
  const tool = toolChangeCode(toolNumber)
  const date = formatToolChangeDate(dateText, year)
  const parsedDate = new Date(`${date}T00:00:00Z`)
  if (!Number.isFinite(parsedDate.valueOf()) || parsedDate.toISOString().slice(0, 10) !== date) {
    throw new Error('日期請輸入有效日期，例如 12/01、1201 或 2026-12-01')
  }
  const time = formatToolChangeTime(timeText)
  if (!toolChangeTimePattern.test(time)) throw new Error('時間請輸入 24 小時制，例如 0830 或 08:30')

  const pieces = Number(piecesText.replaceAll(',', ''))
  if (!/^(?:\d+|\d{1,3}(?:,\d{3})+)$/.test(piecesText) || pieces > 2147483647) throw new Error('壽命顆數須為 0 至 2,147,483,647 的整數')
  const actionCode = actionText.normalize('NFKC')
  if (actionCode !== '1' && actionCode !== '2') throw new Error('處置方式請輸入 1（換一角）或 2（換一片）')
  const action: ToolChangeInput['change_action'] = actionCode === '1' ? 'edge' : 'insert'
  const reasonCode = toolChangeCode(reasonText.normalize('NFKC')) as ToolChangeInput['reason']
  const knownReason = Object.hasOwn(TOOL_CHANGE_REASONS, reasonCode)
  return { tool, date, time, pieces: String(pieces), reason: knownReason ? reasonCode : 'D' as const, action, notes: knownReason ? '' : reasonText.trim() }
}

export function cleanToolPosition(input: ToolPosition): ToolPosition {
  const position = {
    product_code: toolChangeCode(input.product_code), machine: toolChangeCode(input.machine), tool_number: toolChangeCode(input.tool_number),
    insert_spec: input.insert_spec.trim(), holder_spec: input.holder_spec.trim(),
  }
  if (Object.values(position).some((value) => !value)) throw new Error('請填寫產品編號、機台、刀號、刀片及刀柄規格')
  const { default_life } = input
  if (default_life != null && (!Number.isInteger(default_life) || default_life < 1 || default_life > 2147483647)) {
    throw new Error('預設壽命須為 1 至 2,147,483,647 的整數')
  }
  return default_life === undefined ? position : { ...position, default_life }
}

export function cleanToolChange(input: ToolChangeInput): ToolChangeInput {
  const [date, time] = toolChangeNow()
  const { changed_on, changed_time, piece_count, change_action, reason } = input
  const change = { tool_number: toolChangeCode(input.tool_number), changed_on, changed_time, piece_count, change_action, reason, notes: input.notes.trim() }
  const parsedDate = new Date(`${change.changed_on}T00:00:00Z`)
  if (!/^\d{4}-\d{2}-\d{2}$/.test(change.changed_on) || !Number.isFinite(parsedDate.valueOf()) || parsedDate.toISOString().slice(0, 10) !== change.changed_on
    || !toolChangeTimePattern.test(change.changed_time) || `${change.changed_on} ${change.changed_time}` > `${date} ${time}`) {
    throw new Error('請輸入有效的換刀日期、時間，並且不晚於現在')
  }
  if (!Number.isInteger(change.piece_count) || change.piece_count < 0 || change.piece_count > 2147483647) throw new Error('壽命顆數須為 0 至 2,147,483,647 的整數')
  if (!change.tool_number || !Object.hasOwn(TOOL_CHANGE_ACTIONS, change.change_action) || !Object.hasOwn(TOOL_CHANGE_REASONS, change.reason)) throw new Error('請選擇刀號、換刀方式及原因')
  if (change.reason === 'D' && !change.notes) throw new Error('請填寫其他原因說明')
  return change
}
