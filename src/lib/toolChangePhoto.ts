import { FunctionsHttpError } from '@supabase/supabase-js'
import { supabase } from './supabase'
import { formatToolChangeDate, formatToolChangeTime, toolChangeCode } from './toolChanges'
import { TOOL_CHANGE_REASONS, type ToolChangeInput } from '../types'

export type ToolChangePhotoRow = Record<'tool' | 'date' | 'time' | 'pieces' | 'reason' | 'action', string>

const photoFields = ['tool', 'date', 'time', 'pieces', 'reason', 'action'] as const

export function toolChangeDraftFromPhoto(row: ToolChangePhotoRow, year: string, tools: ReadonlySet<string>) {
  const tool = toolChangeCode(row.tool.normalize('NFKC'))
  const date = formatToolChangeDate(row.date.normalize('NFKC'), year)
  const time = formatToolChangeTime(row.time.normalize('NFKC').replace(/^(\d):/, '0$1:'))
  const pieces = row.pieces.normalize('NFKC').replace(/\s*顆$/, '').trim()
  const reasonCode = toolChangeCode(row.reason.normalize('NFKC'))
  const reason = Object.hasOwn(TOOL_CHANGE_REASONS, reasonCode) ? reasonCode as ToolChangeInput['reason']
    : (Object.entries(TOOL_CHANGE_REASONS).find(([, label]) => label === row.reason.trim())?.[0] ?? '') as ToolChangeInput['reason'] | ''
  const actionText = row.action.normalize('NFKC').trim()
  const actions: Record<string, ToolChangeInput['change_action']> = {
    '1': 'edge', 換一角: 'edge', 換角: 'edge', '2': 'insert', 換一片: 'insert', 換片: 'insert',
  }
  return {
    tool: tools.has(tool) ? tool : '',
    date: /^\d{4}-\d{2}-\d{2}$/.test(date) ? date : '',
    time: /^(?:[01]\d|2[0-3]):[0-5]\d$/.test(time) ? time : '',
    pieces: /^(?:\d+|\d{1,3}(?:,\d{3})+)$/.test(pieces) && Number(pieces.replaceAll(',', '')) <= 2147483647
      ? pieces.replaceAll(',', '') : '',
    reason,
    action: Object.hasOwn(actions, actionText) ? actions[actionText] : '' as const,
    notes: reason ? '' : row.reason.trim(),
  }
}

async function preparePhoto(file: File) {
  if (!file.size || file.size > 30 * 1024 * 1024) throw new Error('請選擇 30 MB 以內的照片。')
  const url = URL.createObjectURL(file)
  try {
    const image = new Image()
    image.src = url
    await image.decode().catch(() => { throw new Error('無法開啟照片，請改用 JPG、PNG 或手機相機重拍。') })
    if (!image.naturalWidth || !image.naturalHeight) throw new Error('無法讀取照片尺寸。')
    const scale = Math.min(1, 2600 / Math.max(image.naturalWidth, image.naturalHeight))
    const canvas = document.createElement('canvas')
    canvas.width = Math.max(1, Math.round(image.naturalWidth * scale))
    canvas.height = Math.max(1, Math.round(image.naturalHeight * scale))
    const context = canvas.getContext('2d', { alpha: false })
    if (!context) throw new Error('此裝置無法處理照片。')
    context.fillStyle = '#fff'
    context.fillRect(0, 0, canvas.width, canvas.height)
    context.drawImage(image, 0, 0, canvas.width, canvas.height)
    const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, 'image/jpeg', 0.9))
    if (!blob || blob.size > 4 * 1024 * 1024) throw new Error('照片處理失敗，請裁切紀錄區域或重拍。')
    return blob
  } finally {
    URL.revokeObjectURL(url)
  }
}

export async function recognizeToolChangePhoto(file: File, signal: AbortSignal): Promise<ToolChangePhotoRow[]> {
  if (!supabase) throw new Error('拍照辨識須登入雲端系統。')
  const photo = await preparePhoto(file)
  signal.throwIfAborted()
  const { data, error } = await supabase.functions.invoke<{ rows: ToolChangePhotoRow[] }>('tool-change-photo', {
    body: photo, headers: { 'Content-Type': 'image/jpeg' }, signal, timeout: 85_000,
  })
  if (error instanceof FunctionsHttpError) {
    const response = await error.context.json().catch(() => null) as { error?: unknown } | null
    if (typeof response?.error === 'string') throw new Error(response.error)
  }
  if (error) throw new Error('無法連線至照片辨識服務，請確認服務已啟用後再試。')
  if (!Array.isArray(data?.rows) || data.rows.length > 50 || data.rows.some((row) =>
    !row || photoFields.some((field) => typeof row[field] !== 'string'))) {
    throw new Error('辨識結果格式錯誤，請重拍或使用手動輸入。')
  }
  const rows = data.rows.filter((row) => photoFields.some((field) => row[field].trim()))
  if (!rows.length) throw new Error('這張照片沒有讀到可帶入的換刀紀錄，請對準手寫資料重拍。')
  return rows
}
