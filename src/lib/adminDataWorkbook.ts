import type ExcelJS from 'exceljs'
import type { AdminDataPayload, AdminMachineProfileRow, AdminMachineServiceRow, AdminMovementRow, AdminOptionRow, AdminProductRow, AdminProductionRow } from './adminData'
import { createQrCodeDataUrl } from './barcode'
import { PRODUCTION_OVERTIME, PRODUCTION_STAGES, TOOL_CHANGE_ACTIONS, TOOL_CHANGE_REASONS, productionStageOf, type ForecastCapacityRecord, type ProductionOvertime, type StoredProductionStage, type ToolChangeRow, type ToolPosition } from '../types'
import { cleanToolChange, cleanToolPosition, toolChangeRegistrationMillis } from './toolChanges'

const SHEETS = {
  guide: '使用說明', products: '刀具資料', movements: '出入庫歷史', production: '加工數量', options: '管理選項',
  machineProfiles: '機台基本資料', machineService: '保養維修紀錄', qrLabels: 'QR Code 標籤',
  toolPositions: '換刀刀位設定', toolChanges: '換刀紀錄', toolChangeProducts: '換刀產品編號',
} as const

type CellRow = Record<string, unknown>

const text = (value: unknown) => String(value ?? '').trim()
const upper = (value: unknown) => text(value).toUpperCase()
const number = (value: unknown, field: string, row: number, integer = false) => {
  const parsed = typeof value === 'number' ? value : Number(String(value ?? '').replaceAll(',', '').trim())
  if (!Number.isFinite(parsed) || (integer && !Number.isInteger(parsed))) throw new Error(`${field}第 ${row} 列不是有效數字`)
  return parsed
}
const optionalNumber = (value: unknown, field: string, row: number) => text(value) === '' ? null : number(value, field, row)
const localDate = (value: unknown, field: string, row: number, optional = false) => {
  if (value instanceof Date && !Number.isNaN(value.valueOf())) {
    const y = value.getFullYear(); const m = String(value.getMonth() + 1).padStart(2, '0'); const d = String(value.getDate()).padStart(2, '0')
    return `${y}-${m}-${d}`
  }
  const raw = text(value).replaceAll('/', '-')
  if (optional && !raw) return null
  const match = raw.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/)
  if (!match) throw new Error(`${field}第 ${row} 列日期格式不正確，請使用 YYYY-MM-DD`)
  const result = `${match[1]}-${match[2].padStart(2, '0')}-${match[3].padStart(2, '0')}`
  const checked = new Date(`${result}T00:00:00`)
  if (Number.isNaN(checked.valueOf()) || checked.getFullYear() !== Number(match[1]) || checked.getMonth() + 1 !== Number(match[2]) || checked.getDate() !== Number(match[3])) throw new Error(`${field}第 ${row} 列日期不存在`)
  return result
}

function addDataSheet(workbook: ExcelJS.Workbook, name: string, data: Record<string, string | number>[], columns: { header: string; key: string; width: number }[]) {
  const sheet = workbook.addWorksheet(name)
  sheet.columns = columns
  sheet.addRows(data)
  sheet.views = [{ state: 'frozen', ySplit: 1 }]
  sheet.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: Math.max(2, data.length + 1), column: columns.length },
  }
  const header = sheet.getRow(1)
  header.height = 25
  header.font = { name: 'Microsoft JhengHei', bold: true, color: { argb: 'FFFFFFFF' } }
  header.alignment = { vertical: 'middle', horizontal: 'center' }
  header.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF176B8F' } }
  sheet.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return
    row.height = 22
    row.font = { name: 'Microsoft JhengHei', size: 10, color: { argb: 'FF172126' } }
    row.alignment = { vertical: 'middle' }
    row.eachCell((cell) => {
      cell.border = { bottom: { style: 'thin', color: { argb: 'FFDCE3E6' } } }
    })
  })
  return sheet
}

async function addQrLabelSheet(workbook: ExcelJS.Workbook, products: AdminProductRow[]) {
  const sheet = workbook.addWorksheet(SHEETS.qrLabels, {
    properties: { defaultRowHeight: 21 },
    pageSetup: {
      paperSize: 9,
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      margins: { left: 0.25, right: 0.25, top: 0.35, bottom: 0.35, header: 0.1, footer: 0.1 },
    },
  })
  sheet.views = [{ showGridLines: false }]
  sheet.columns = [9, 9, 16, 16, 3, 9, 9, 16, 16].map((width) => ({ width }))
  sheet.mergeCells('A1:I1')
  const title = sheet.getCell('A1')
  title.value = '詮栩 CNC 雲端系統｜刀具 QR Code 標籤'
  title.font = { name: 'Microsoft JhengHei', size: 16, bold: true, color: { argb: 'FF172126' } }
  title.alignment = { horizontal: 'center', vertical: 'middle' }
  title.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE9F3F1' } }
  sheet.getRow(1).height = 30

  const labelProducts = products.filter((product) => product.barcode.trim())
  if (!labelProducts.length) {
    sheet.mergeCells('A3:I5')
    const empty = sheet.getCell('A3')
    empty.value = '目前沒有已綁定條碼的刀具'
    empty.font = { name: 'Microsoft JhengHei', size: 14, color: { argb: 'FF68777E' } }
    empty.alignment = { horizontal: 'center', vertical: 'middle' }
    return
  }

  const qrImages = await Promise.all(labelProducts.map((product) => createQrCodeDataUrl(product.barcode, 320)))
  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FFB7C3C8' } },
    left: { style: 'thin', color: { argb: 'FFB7C3C8' } },
    bottom: { style: 'thin', color: { argb: 'FFB7C3C8' } },
    right: { style: 'thin', color: { argb: 'FFB7C3C8' } },
  }

  labelProducts.forEach((product, index) => {
    const blockRow = 3 + Math.floor(index / 2) * 5
    const leftColumn = index % 2 === 0 ? 1 : 6
    const textStart = leftColumn + 2
    const textEnd = leftColumn + 3

    for (let row = blockRow; row < blockRow + 5; row += 1) {
      sheet.getRow(row).height = 21
      for (let column = leftColumn; column <= leftColumn + 3; column += 1) {
        const cell = sheet.getCell(row, column)
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFFF' } }
        cell.border = thinBorder
      }
      sheet.mergeCells(row, textStart, row, textEnd)
    }
    sheet.mergeCells(blockRow, leftColumn, blockRow + 4, leftColumn + 1)

    const values = [
      { value: product.code, size: 14, bold: true, color: 'FFC68A00' },
      { value: product.name || product.specification, size: 11, bold: true, color: 'FF172126' },
      { value: `條碼：${product.barcode}`, size: 9, bold: false, color: 'FF34454D' },
      { value: `${product.category}${product.brand ? `｜${product.brand}` : ''}`, size: 9, bold: false, color: 'FF52636B' },
      { value: product.supplier ? `供應商：${product.supplier}` : '供應商：—', size: 9, bold: false, color: 'FF52636B' },
    ]
    values.forEach((item, offset) => {
      const cell = sheet.getCell(blockRow + offset, textStart)
      cell.value = item.value
      cell.font = { name: 'Microsoft JhengHei', size: item.size, bold: item.bold, color: { argb: item.color } }
      cell.alignment = { vertical: 'middle', wrapText: true }
    })

    const imageId = workbook.addImage({ base64: qrImages[index], extension: 'png' })
    sheet.addImage(imageId, {
      tl: { col: leftColumn - 1 + 0.25, row: blockRow - 1 + 0.2 },
      ext: { width: 112, height: 112 },
      editAs: 'oneCell',
    })
  })

  sheet.pageSetup.printArea = `A1:I${3 + Math.ceil(labelProducts.length / 2) * 5}`
}

/* 「資料備份／還原」的「完整 Excel 與 QR Code 標籤匯出」：全程使用 ExcelJS，避免不同 Excel 套件轉換後產生損壞的篩選器定義。 */
const toolPositionColumns = [
  { header: '產品編號', key: 'product_code', width: 26 }, { header: '機台', key: 'machine', width: 14 },
  { header: '刀號', key: 'tool_number', width: 12 }, { header: '刀片規格', key: 'insert_spec', width: 25 },
  { header: '刀柄規格', key: 'holder_spec', width: 25 },
]

function addToolChangeSheet(workbook: ExcelJS.Workbook, records: ToolChangeRow[], includeRegistrationTime = false) {
  const sheet = addDataSheet(workbook, SHEETS.toolChanges, records.map((record) => ({
    ...record, changed_time: record.changed_time.slice(0, 5), change_action: TOOL_CHANGE_ACTIONS[record.change_action],
    reason: `${record.reason} ${TOOL_CHANGE_REASONS[record.reason]}`, created_at: record.created_at ?? '',
  })), [...toolPositionColumns,
    { header: '日期', key: 'changed_on', width: 14 }, { header: '時間', key: 'changed_time', width: 12 },
    { header: '壽命（顆）', key: 'piece_count', width: 15 }, { header: '換刀方式', key: 'change_action', width: 14 },
    { header: '原因', key: 'reason', width: 20 }, { header: '說明', key: 'notes', width: 35 },
    ...(includeRegistrationTime ? [{ header: '登記時間', key: 'created_at', width: 38 }] : []),
  ])
  if (includeRegistrationTime) sheet.getColumn('created_at').hidden = true
}

async function downloadWorkbook(workbook: ExcelJS.Workbook, filename: string) {
  const finalWorkbook = await workbook.xlsx.writeBuffer()
  const downloadUrl = URL.createObjectURL(new Blob([finalWorkbook], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }))
  const link = document.createElement('a')
  link.href = downloadUrl
  link.download = filename
  document.body.appendChild(link)
  link.click()
  link.remove()
  window.setTimeout(() => URL.revokeObjectURL(downloadUrl), 1000)
}

export async function downloadToolChangeWorkbook(records: ToolChangeRow[], product: string, machine: string) {
  const { default: ExcelJS } = await import('exceljs')
  const workbook = new ExcelJS.Workbook()
  addToolChangeSheet(workbook, records)
  const code = `${product}_${machine}`.replace(/[<>:"/\\|?*\x00-\x1F]/g, '_').slice(0, 120)
  await downloadWorkbook(workbook, `${code}_換刀紀錄.xlsx`)
}

export async function downloadAdminWorkbook(payload: AdminDataPayload, exportedAt: string) {
  const { default: ExcelJS } = await import('exceljs')
  const workbook = new ExcelJS.Workbook()
  workbook.creator = '詮栩 CNC 雲端系統'
  workbook.created = new Date(exportedAt)
  workbook.modified = new Date()
  const guide = workbook.addWorksheet(SHEETS.guide)
  guide.addRows([
    ['詮栩 CNC 雲端系統｜完整資料備份'],
    ['匯出時間', new Date(exportedAt).toLocaleString('zh-TW')],
    [],
    ['使用方式'],
    ['1', '保留工作表名稱與第一列欄位名稱。'],
    ['2', '整理資料後，回到首頁「資料備份／還原」選擇本檔匯入。'],
    ['3', '匯入會完整取代雲端資料，請先保留一份未修改的備份。'],
    ['4', '「品名（自動組合）」只供閱讀，匯入時會依規格等欄位重新產生。'],
    ['5', '修改「目前庫存」時，系統會自動建立一筆「Excel 匯入盤點調整」紀錄。'],
    ['6', '「QR Code 標籤」會列出所有已綁定條碼的刀具，可直接列印；匯入時只讀取「刀具資料」中的條碼文字。'],
  ])
  guide.columns = [{ width: 12 }, { width: 78 }]
  guide.mergeCells('A1:B1')
  guide.getRow(1).height = 32
  guide.getCell('A1').font = { name: 'Microsoft JhengHei', size: 17, bold: true, color: { argb: 'FF172126' } }
  guide.getCell('A1').alignment = { vertical: 'middle', horizontal: 'center' }
  guide.getCell('A1').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE9F3F1' } }
  guide.eachRow((row, rowNumber) => {
    if (rowNumber > 1) row.font = { name: 'Microsoft JhengHei', size: 11, color: { argb: 'FF27363D' } }
    row.alignment = { vertical: 'middle', wrapText: true }
  })

  addDataSheet(workbook, SHEETS.products, payload.products.map((p) => ({
    code: p.code, barcode: p.barcode || '', category: p.category, specification: p.specification, size: p.size,
    chipbreaker: p.chipbreaker, material: p.material, name: p.name || '', brand: p.brand, supplier: p.supplier,
    unit: p.unit, stock: p.stock_quantity, price: p.unit_price, purchasedAt: p.purchased_at || '', notes: p.notes,
  })), [
    { header: '刀具編號', key: 'code', width: 14 }, { header: '條碼', key: 'barcode', width: 20 },
    { header: '分類', key: 'category', width: 10 }, { header: '規格', key: 'specification', width: 18 },
    { header: '尺寸', key: 'size', width: 14 }, { header: '斷屑槽', key: 'chipbreaker', width: 12 },
    { header: '材質', key: 'material', width: 14 }, { header: '品名（自動組合）', key: 'name', width: 34 },
    { header: '廠牌', key: 'brand', width: 16 }, { header: '供應商', key: 'supplier', width: 16 },
    { header: '單位', key: 'unit', width: 9 }, { header: '目前庫存', key: 'stock', width: 12 },
    { header: '最新單價', key: 'price', width: 12 }, { header: '最近購入日期', key: 'purchasedAt', width: 14 },
    { header: '備註', key: 'notes', width: 30 },
  ])

  addDataSheet(workbook, SHEETS.movements, payload.movements.map((m, index) => ({
    sequence: m.sequence || index + 1, productCode: m.product_code, type: m.movement_type === 'in' ? '入庫' : '出庫',
    date: m.movement_date, quantity: m.quantity, price: m.unit_price ?? '', supplier: m.supplier, notes: m.notes,
  })), [
    { header: '紀錄順序', key: 'sequence', width: 12 }, { header: '刀具編號', key: 'productCode', width: 14 },
    { header: '類型', key: 'type', width: 10 }, { header: '日期', key: 'date', width: 14 },
    { header: '數量', key: 'quantity', width: 10 }, { header: '單價', key: 'price', width: 12 },
    { header: '供應商', key: 'supplier', width: 18 }, { header: '備註', key: 'notes', width: 34 },
  ])

  addDataSheet(workbook, SHEETS.production, payload.production_records.map((r) => ({
    date: r.work_date, productCode: r.product_code, machine: r.machine, hours: r.hours,
    minutes: r.minutes, quantity: r.quantity, notes: r.notes, stage: PRODUCTION_STAGES[productionStageOf(r.process_stage)], run: r.production_run_id ?? '',
    overtime: PRODUCTION_OVERTIME[r.overtime ?? 'none'],
  })), [
    { header: '日期', key: 'date', width: 14 }, { header: '產品編號', key: 'productCode', width: 24 },
    { header: '機台', key: 'machine', width: 12 }, { header: '時', key: 'hours', width: 9 },
    { header: '分', key: 'minutes', width: 9 }, { header: '數量', key: 'quantity', width: 12 },
    { header: '加班', key: 'overtime', width: 12 },
    { header: '備註', key: 'notes', width: 34 }, { header: '加工類型', key: 'stage', width: 12 }, { header: '加工輪次 ID', key: 'run', width: 39 },
  ])

  addDataSheet(workbook, SHEETS.options, payload.production_options.map((o) => ({
    type: o.option_type === 'product' ? '產品編號' : '機台', value: o.value,
    orderQuantity: o.order_quantity ?? '', dueDate: o.due_date ?? '', completedOn: o.completed_on ?? '',
    orderLocked: o.option_type === 'product' ? (o.order_locked ? '已鎖定' : '未鎖定') : '',
    orderPosition: o.order_position ?? '',
    activeRun: o.active_production_run_id ?? '',
    activeProduct: o.active_production_product_code ?? '',
    activeStage: o.active_production_stage ? PRODUCTION_STAGES[productionStageOf(o.active_production_stage)] : '',
    dispatchProduct: o.dispatch_product_code ?? '',
    dispatchStage: o.dispatch_stage ? (o.dispatch_product_code ? PRODUCTION_STAGES[o.dispatch_stage] : '目前無派工') : '',
  })), [
    { header: '類型', key: 'type', width: 16 }, { header: '值', key: 'value', width: 32 },
    { header: '訂單數量', key: 'orderQuantity', width: 16 }, { header: '交期', key: 'dueDate', width: 16 },
    { header: '完工日期', key: 'completedOn', width: 16 },
    { header: '訂單鎖定', key: 'orderLocked', width: 14 },
    { header: '訂單排序', key: 'orderPosition', width: 14 },
    { header: '目前加工輪次 ID', key: 'activeRun', width: 39 },
    { header: '目前加工產品', key: 'activeProduct', width: 24 },
    { header: '目前加工類型', key: 'activeStage', width: 16 },
    { header: '派工產品', key: 'dispatchProduct', width: 24 },
    { header: '派工類型', key: 'dispatchStage', width: 16 },
  ])

  addDataSheet(workbook, SHEETS.machineProfiles, (payload.machine_profiles ?? []).map((machine) => ({
    code: machine.machine_code, active: machine.machine_active ? '使用中' : '停用', name: machine.name ?? '',
    brand: machine.brand ?? '', model: machine.model ?? '', serial: machine.serial_number ?? '',
    purchased: machine.purchased_on ?? '', started: machine.started_on ?? '', notes: machine.notes ?? '',
  })), [
    { header: '機台編號', key: 'code', width: 16 }, { header: '狀態', key: 'active', width: 12 },
    { header: '機台名稱', key: 'name', width: 22 }, { header: '廠牌', key: 'brand', width: 16 },
    { header: '型號', key: 'model', width: 18 }, { header: '出廠序號', key: 'serial', width: 18 },
    { header: '購入日期', key: 'purchased', width: 14 }, { header: '啟用日期', key: 'started', width: 14 },
    { header: '備註', key: 'notes', width: 34 },
  ])

  addDataSheet(workbook, SHEETS.machineService, (payload.machine_service_records ?? []).map((record) => ({
    code: record.machine_code, date: record.service_date, type: record.service_type === 'maintenance' ? '保養' : '維修',
    description: record.description, technician: record.technician, cost: record.cost ?? '', downtime: record.downtime_minutes ?? '',
  })), [
    { header: '機台編號', key: 'code', width: 16 }, { header: '日期', key: 'date', width: 14 },
    { header: '類型', key: 'type', width: 12 }, { header: '處理內容', key: 'description', width: 40 },
    { header: '處理人員／廠商', key: 'technician', width: 24 }, { header: '費用', key: 'cost', width: 14 },
    { header: '停機分鐘', key: 'downtime', width: 14 },
  ])

  if (payload.tool_change_product_codes || payload.deleted_tool_change_product_codes) {
    const columns = [{ header: '產品編號', key: 'code', width: 24 }]
    if (payload.deleted_tool_change_product_codes) columns.push({ header: '狀態', key: 'status', width: 14 })
    const active = (payload.tool_change_product_codes ?? []).map((code) => ({ code, status: '使用中' }))
    const deleted = (payload.deleted_tool_change_product_codes ?? []).map((code) => ({ code, status: '已刪除' }))
    addDataSheet(workbook, SHEETS.toolChangeProducts, [...active, ...deleted], columns)
  }
  if (payload.tool_positions) {
    const columns = payload.tool_positions.some((item) => item.default_life !== undefined)
      ? [...toolPositionColumns, { header: '預設壽命（顆）', key: 'default_life', width: 16 }]
      : toolPositionColumns
    addDataSheet(workbook, SHEETS.toolPositions, payload.tool_positions.map((item) => ({ ...item, default_life: item.default_life ?? '' })), columns)
  }
  if (payload.tool_change_records) addToolChangeSheet(workbook, payload.tool_change_records, payload.tool_change_records.some((record) => record.created_at !== undefined))
  await addQrLabelSheet(workbook, payload.products)
  const day = new Date().toLocaleDateString('sv-SE')
  await downloadWorkbook(workbook, `詮栩CNC完整備份_${day}.xlsx`)
}

export interface WorkbookPreview {
  payload: AdminDataPayload
  summary: { products: number; movements: number; productionRecords: number; options: number; machineProfiles: number; machineServiceRecords: number; toolPositions?: number; toolChanges?: number; toolChangeProducts?: number }
}

function parseToolPosition(row: CellRow, defaultLife?: number | null): ToolPosition {
  return cleanToolPosition({
    product_code: text(row['產品編號']), machine: text(row['機台']), tool_number: text(row['刀號']),
    insert_spec: text(row['刀片規格']), holder_spec: text(row['刀柄規格']),
    default_life: defaultLife,
  })
}

function parseProductionRunId(value: unknown, sheet: string, row: number) {
  const runId = text(value).toLowerCase()
  if (runId && !/^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/.test(runId)) throw new Error(`${sheet}第 ${row} 列的加工輪次 ID 格式不正確`)
  return runId || undefined
}

function parseProductionStage(label: string): StoredProductionStage | undefined {
  const value = label.replace(/\s/g, '')
  if (value === PRODUCTION_STAGES.single || value === '單工程') return 'single'
  if (value === PRODUCTION_STAGES.A || value === 'A工程') return 'A'
  if (value === 'B工程') return 'B'
}

function parseProductionOvertime(label: string, row: number) {
  const compactLabel = label.replace(/\s/g, '')
  const overtime = (Object.keys(PRODUCTION_OVERTIME) as ProductionOvertime[])
    .find((value) => value === compactLabel || PRODUCTION_OVERTIME[value].replace(/\s/g, '') === compactLabel)
  if (compactLabel && !overtime) throw new Error(`加工數量第 ${row} 列的加班須為無加班、6 點、7 點、8 點或空白`)
  return overtime
}

export async function parseForecastHistoryWorkbook(file: File): Promise<ForecastCapacityRecord[]> {
  const { read, utils } = await import('xlsx')
  const workbook = read(await file.arrayBuffer(), { type: 'array', cellDates: true })
  const sheet = workbook.Sheets[SHEETS.production]
  if (!sheet) throw new Error('找不到「加工數量」工作表，請使用加工數量匯出的 Excel。')
  const rows = utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '', raw: true })
  const titleCode = text(rows[0]?.[0]).match(/^產品編號\s*[：:]\s*(.+)$/)?.[1]
  const headerIndex = titleCode ? 1 : 0
  const headers = (rows[headerIndex] ?? []).map(text)
  const dateColumn = headers.indexOf('日期')
  const machineColumn = headers.indexOf('機台')
  const quantityColumn = headers.indexOf('數量')
  const orderColumn = headers.indexOf('產品編號')
  const stageColumn = headers.indexOf('加工類型') >= 0 ? headers.indexOf('加工類型') : headers.indexOf('工程')
  const overtimeColumn = headers.indexOf('加班')
  if ([dateColumn, machineColumn, quantityColumn].includes(-1) || (!titleCode && orderColumn === -1)) {
    throw new Error('「加工數量」需有日期、機台、數量及產品編號。')
  }

  const records: ForecastCapacityRecord[] = []
  for (let index = headerIndex + 1; index < rows.length; index += 1) {
    const cells = rows[index]
    if (titleCode && text(cells[dateColumn]) === '類型合計') break
    if (!cells.some((cell) => text(cell))) continue
    const row = index + 1
    const productCode = upper(titleCode ?? cells[orderColumn])
    const machine = upper(cells[machineColumn])
    if (!productCode || !machine) throw new Error(`加工數量第 ${row} 列缺少產品編號或機台`)
    const quantity = number(cells[quantityColumn], '加工數量「數量」', row, true)
    if (quantity <= 0 || quantity > 2147483647) throw new Error(`加工數量第 ${row} 列的數量須為有效的正整數`)
    const stageLabel = text(cells[stageColumn])
    const stage = stageLabel ? parseProductionStage(stageLabel) : 'single'
    if (!stage) throw new Error(`加工數量第 ${row} 列的加工類型須為成品或半成品`)
    records.push({
      work_date: localDate(cells[dateColumn], '加工數量「日期」', row)!,
      product_code: productCode, machine, quantity, process_stage: stage,
      overtime: parseProductionOvertime(text(cells[overtimeColumn]), row) ?? 'none',
    })
  }
  if (!records.length) throw new Error('「加工數量」工作表沒有可匯入的加工紀錄。')
  return records
}

export async function parseAdminWorkbook(file: File): Promise<WorkbookPreview> {
  const { read, utils } = await import('xlsx')
  const workbook = read(await file.arrayBuffer(), { type: 'array', cellDates: true })
  const rows = (sheetName: string) => {
    const sheet = workbook.Sheets[sheetName]
    if (!sheet) throw new Error(`找不到「${sheetName}」工作表，請使用系統匯出的 Excel 範本`)
    return utils.sheet_to_json<CellRow>(sheet, { defval: '', raw: true })
  }
  const errors: string[] = []
  let products: AdminProductRow[] = []
  let movements: AdminMovementRow[] = []
  let productionRecords: AdminProductionRow[] = []
  let options: AdminOptionRow[] = []
  let machineProfiles: AdminMachineProfileRow[] = []
  let machineService: AdminMachineServiceRow[] = []
  let toolPositions: ToolPosition[] | undefined
  let toolChanges: ToolChangeRow[] | undefined
  let toolChangeProducts: string[] | undefined
  let deletedToolChangeProducts: string[] | undefined

  try {
    products = rows(SHEETS.products).filter((r) => Object.values(r).some((v) => text(v))).map((r, i) => {
      const row = i + 2; const code = upper(r['刀具編號']); const category = text(r['分類'])
      if (!code) throw new Error(`刀具資料第 ${row} 列缺少刀具編號`)
      if (!['刀片', '鑽銑刀', '刀柄', '其他'].includes(category)) throw new Error(`刀具資料第 ${row} 列分類不正確`)
      const stock = number(r['目前庫存'], '刀具資料「目前庫存」', row, true)
      const price = number(r['最新單價'], '刀具資料「最新單價」', row)
      if (stock < 0 || price < 0) throw new Error(`刀具資料第 ${row} 列的庫存或單價不可小於 0`)
      return { code, barcode: text(r['條碼']), category, specification: text(r['規格']), size: text(r['尺寸']), chipbreaker: text(r['斷屑槽']), material: text(r['材質']), brand: text(r['廠牌']), supplier: text(r['供應商']), unit: text(r['單位']) || '個', stock_quantity: stock, unit_price: price, purchased_at: localDate(r['最近購入日期'], '刀具資料「最近購入日期」', row, true), notes: text(r['備註']) }
    })
    const duplicate = products.find((p, index) => products.findIndex((q) => q.code === p.code) !== index)
    if (duplicate) throw new Error(`刀具編號「${duplicate.code}」重複`)
    const duplicateBarcode = products.find((p, index) => p.barcode && products.findIndex((q) => q.barcode.toLowerCase() === p.barcode.toLowerCase()) !== index)
    if (duplicateBarcode) throw new Error(`條碼「${duplicateBarcode.barcode}」重複`)
  } catch (error) { errors.push(error instanceof Error ? error.message : '刀具資料格式錯誤') }

  try {
    movements = rows(SHEETS.movements).filter((r) => Object.values(r).some((v) => text(v))).map((r, i) => {
      const row = i + 2; const productCode = upper(r['刀具編號']); const type = text(r['類型'])
      if (!productCode) throw new Error(`出入庫歷史第 ${row} 列缺少刀具編號`)
      if (!['入庫', '出庫', 'in', 'out'].includes(type)) throw new Error(`出入庫歷史第 ${row} 列類型必須是入庫或出庫`)
      const quantity = number(r['數量'], '出入庫歷史「數量」', row, true)
      if (quantity <= 0) throw new Error(`出入庫歷史第 ${row} 列數量必須大於 0`)
      return { sequence: optionalNumber(r['紀錄順序'], '出入庫歷史「紀錄順序」', row) || i + 1, product_code: productCode, movement_type: (type === '入庫' || type === 'in') ? 'in' as const : 'out' as const, movement_date: localDate(r['日期'], '出入庫歷史「日期」', row)!, quantity, unit_price: optionalNumber(r['單價'], '出入庫歷史「單價」', row), supplier: text(r['供應商']), notes: text(r['備註']) }
    }).sort((a, b) => (a.sequence || 0) - (b.sequence || 0))
  } catch (error) { errors.push(error instanceof Error ? error.message : '出入庫歷史格式錯誤') }

  try {
    productionRecords = rows(SHEETS.production).filter((r) => Object.values(r).some((v) => text(v))).map((r, i) => {
      const row = i + 2; const productCode = upper(r['產品編號']); const machine = upper(r['機台'])
      if (!productCode || !machine) throw new Error(`加工數量第 ${row} 列缺少產品編號或機台`)
      const hours = number(r['時'], '加工數量「時」', row, true); const minutes = number(r['分'], '加工數量「分」', row, true); const quantity = number(r['數量'], '加工數量「數量」', row, true)
      if (hours < 0 || minutes < 0 || minutes > 59 || quantity <= 0) throw new Error(`加工數量第 ${row} 列的時間或數量不正確`)
      const stageLabel = text(r['加工類型'] ?? r['工程'])
      const stage = stageLabel ? parseProductionStage(stageLabel) : 'single'
      if (!stage) throw new Error(`加工數量第 ${row} 列的加工類型須為成品或半成品`)
      const run = parseProductionRunId(r['加工輪次 ID'], '加工數量', row)
      const overtime = parseProductionOvertime(text(r['加班']), row)
      return { work_date: localDate(r['日期'], '加工數量「日期」', row)!, product_code: productCode, process_stage: stage, machine, hours, minutes, quantity, notes: text(r['備註']),
        ...(overtime ? { overtime } : {}), ...(run ? { production_run_id: run } : {}) }
    })
  } catch (error) { errors.push(error instanceof Error ? error.message : '加工數量格式錯誤') }

  try {
    options = rows(SHEETS.options).filter((r) => Object.values(r).some((v) => text(v))).map((r, i) => {
      const type = text(r['類型']); const value = upper(r['值'])
      if (!['產品編號', '機台', 'product', 'machine'].includes(type) || !value) throw new Error(`管理選項第 ${i + 2} 列格式不正確`)
      const row = i + 2
      if (type === '機台' || type === 'machine') {
        const dispatchProduct = upper(r['派工產品'])
        const dispatchLabel = text(r['派工類型'])
        const option: AdminOptionRow = { option_type: 'machine', value }
        if (dispatchLabel === '目前無派工' && !dispatchProduct) {
          option.dispatch_product_code = null
          option.dispatch_stage = 'single'
        } else if (dispatchProduct || dispatchLabel) {
          const dispatchStage = parseProductionStage(dispatchLabel)
          if (!dispatchProduct || !dispatchLabel || !dispatchStage) throw new Error(`管理選項第 ${row} 列的派工設定不完整`)
          option.dispatch_product_code = dispatchProduct
          option.dispatch_stage = productionStageOf(dispatchStage)
        }
        const run = parseProductionRunId(r['目前加工輪次 ID'], '管理選項', row)
        const product = upper(r['目前加工產品'])
        const label = text(r['目前加工類型'] ?? r['目前加工工程'])
        if (!run && !product && !label) return option
        const stage = parseProductionStage(label)
        if (!run || !product || !stage) throw new Error(`管理選項第 ${row} 列的目前加工設定不完整`)
        return { ...option, active_production_run_id: run, active_production_product_code: product, active_production_stage: stage }
      }
      const orderQuantity = text(r['訂單數量']) ? number(r['訂單數量'], '管理選項「訂單數量」', row, true) : null
      if (orderQuantity !== null && (orderQuantity < 1 || orderQuantity > 2147483647)) throw new Error(`管理選項第 ${row} 列訂單數量超出有效範圍`)
      const orderLocked = text(r['訂單鎖定'])
      if (orderLocked && orderLocked !== '已鎖定' && orderLocked !== '未鎖定') throw new Error(`管理選項第 ${row} 列「訂單鎖定」須為已鎖定或未鎖定`)
      const orderPosition = text(r['訂單排序']) ? number(r['訂單排序'], '管理選項「訂單排序」', row, true) : null
      if (orderPosition !== null && (orderPosition < 1 || orderPosition > 2147483647)) throw new Error(`管理選項第 ${row} 列訂單排序超出有效範圍`)
      return {
        option_type: 'product' as const, value, order_quantity: orderQuantity,
        due_date: localDate(r['交期'], '管理選項「交期」', row, true),
        completed_on: localDate(r['完工日期'], '管理選項「完工日期」', row, true),
        order_locked: orderLocked === '已鎖定',
        order_position: orderPosition,
      }
    })
    options = options.filter((item, index) => options.findIndex((other) => other.option_type === item.option_type && other.value === item.value) === index)
  } catch (error) { errors.push(error instanceof Error ? error.message : '管理選項格式錯誤') }

  const knownMachineCodes = new Set([...options.filter((option) => option.option_type === 'machine').map((option) => option.value), ...productionRecords.map((record) => record.machine)])
  if (workbook.Sheets[SHEETS.machineProfiles]) {
    try {
      const seen = new Set<string>()
      machineProfiles = rows(SHEETS.machineProfiles).filter((r) => Object.values(r).some((v) => text(v))).map((r, i) => {
        const row = i + 2
        const machineCode = upper(r['機台編號'])
        const status = text(r['狀態'])
        if (!knownMachineCodes.has(machineCode) || seen.has(machineCode)) throw new Error(`機台基本資料第 ${row} 列的機台編號不存在或重複`)
        if (status && status !== '使用中' && status !== '停用') throw new Error(`機台基本資料第 ${row} 列狀態不正確`)
        seen.add(machineCode)
        return {
          machine_code: machineCode, machine_active: status !== '停用',
          name: text(r['機台名稱']), brand: text(r['廠牌']), model: text(r['型號']), serial_number: text(r['出廠序號']),
          purchased_on: localDate(r['購入日期'], '機台基本資料「購入日期」', row, true),
          started_on: localDate(r['啟用日期'], '機台基本資料「啟用日期」', row, true), notes: text(r['備註']),
        }
      })
    } catch (error) { errors.push(error instanceof Error ? error.message : '機台基本資料格式錯誤') }
  }
  if (workbook.Sheets[SHEETS.machineService]) {
    try {
      machineService = rows(SHEETS.machineService).filter((r) => Object.values(r).some((v) => text(v))).map((r, i) => {
        const row = i + 2
        const machineCode = upper(r['機台編號'])
        const type = text(r['類型'])
        const description = text(r['處理內容'])
        if (!knownMachineCodes.has(machineCode) || (type !== '保養' && type !== '維修') || !description) {
          throw new Error(`保養維修紀錄第 ${row} 列的機台、類型或處理內容不正確`)
        }
        const cost = optionalNumber(r['費用'], '保養維修紀錄「費用」', row)
        const downtime = text(r['停機分鐘']) ? number(r['停機分鐘'], '保養維修紀錄「停機分鐘」', row, true) : null
        if ((cost !== null && (cost < 0 || cost > 999999999999.99)) || (downtime !== null && (downtime < 0 || downtime > 2147483647))) {
          throw new Error(`保養維修紀錄第 ${row} 列的費用或停機分鐘超出範圍`)
        }
        return {
          machine_code: machineCode, service_date: localDate(r['日期'], '保養維修紀錄「日期」', row)!,
          service_type: type === '保養' ? 'maintenance' : 'repair',
          description, technician: text(r['處理人員／廠商']), cost, downtime_minutes: downtime,
        }
      })
    } catch (error) { errors.push(error instanceof Error ? error.message : '保養維修紀錄格式錯誤') }
  }

  if (workbook.Sheets[SHEETS.toolChangeProducts]) {
    try {
      const sheet = workbook.Sheets[SHEETS.toolChangeProducts]
      if (text(sheet.A1?.v) !== '產品編號') throw new Error('第一欄標題必須是「產品編號」')
      const hasStatus = text(sheet.B1?.v) === '狀態'
      const codes = new Map<string, boolean>()
      rows(SHEETS.toolChangeProducts).filter((row) => Object.values(row).some(text)).forEach((row, index) => {
        const code = upper(row['產品編號'])
        if (!code) throw new Error(`第 ${index + 2} 列缺少產品編號`)
        const status = hasStatus ? text(row['狀態']) : ''
        if (status && status !== '使用中' && status !== '已刪除') throw new Error(`第 ${index + 2} 列的狀態不正確`)
        const deleted = status === '已刪除'
        if (codes.has(code) && codes.get(code) !== deleted) throw new Error(`第 ${index + 2} 列的產品編號有不同狀態`)
        codes.set(code, deleted)
      })
      toolChangeProducts = [...codes.keys()].filter((code) => !codes.get(code))
      if (hasStatus) deletedToolChangeProducts = [...codes.keys()].filter((code) => codes.get(code))
    } catch (error) { errors.push(`換刀產品編號：${error instanceof Error ? error.message : '格式錯誤'}`) }
  }
  if (workbook.Sheets[SHEETS.toolPositions]) {
    try {
      const seen = new Set<string>()
      toolPositions = rows(SHEETS.toolPositions).filter((row) => Object.values(row).some(text)).map((row, index) => {
        const header = '預設壽命（顆）'
        const life = Object.hasOwn(row, header) ? optionalNumber(row[header], header, index + 2) : undefined
        if (life != null && (!Number.isInteger(life) || life < 1 || life > 2147483647)) {
          throw new Error(`第 ${index + 2} 列的預設壽命須為 1 至 2,147,483,647 的整數`)
        }
        const item = parseToolPosition(row, life)
        const key = JSON.stringify([item.product_code, item.machine, item.tool_number])
        if (seen.has(key)) throw new Error(`換刀刀位設定第 ${index + 2} 列重複`)
        seen.add(key)
        return item
      })
    } catch (error) { errors.push(`換刀刀位設定：${error instanceof Error ? error.message : '格式錯誤'}`) }
  }
  if (workbook.Sheets[SHEETS.toolChanges]) {
    try {
      toolChanges = rows(SHEETS.toolChanges).filter((row) => Object.values(row).some(text)).map((row, index) => {
        try {
          const position = parseToolPosition(row)
          if (!text(row['壽命（顆）'])) throw new Error('請填寫壽命顆數')
          const reason = text(row['原因']).match(/^([A-D])(?:\s|$)/)?.[1]
          const action = Object.entries(TOOL_CHANGE_ACTIONS).find(([, label]) => label === text(row['換刀方式']))?.[0]
          const time = text(row['時間']).match(/^(\d{1,2}):(\d{2})(?::00)?$/)
          const registeredAt = text(row['登記時間'])
          if (registeredAt) {
            if (!/^\d{4}-\d{2}-\d{2}T(?:[01]\d|2[0-3]):[0-5]\d:[0-5]\d(?:\.\d{1,6})?(?:Z|[+-]\d{2}:\d{2})$/.test(registeredAt)
              || !Number.isFinite(toolChangeRegistrationMillis(registeredAt))) throw new Error('登記時間必須是含時區的日期時間')
            localDate(registeredAt.slice(0, 10), '登記時間', index + 2)
          }
          return { ...position, ...(registeredAt ? { created_at: registeredAt } : {}), ...cleanToolChange({ tool_number: position.tool_number,
            changed_on: localDate(row['日期'], '換刀日期', index + 2)!, changed_time: time ? `${time[1].padStart(2, '0')}:${time[2]}` : '',
            piece_count: number(row['壽命（顆）'], '壽命（顆）', index + 2, true), change_action: action as ToolChangeRow['change_action'],
            reason: reason as ToolChangeRow['reason'], notes: text(row['說明']),
          }) }
        } catch (error) { throw new Error(`第 ${index + 2} 列 ${error instanceof Error ? error.message : '格式錯誤'}`) }
      })
    } catch (error) { errors.push(`換刀紀錄：${error instanceof Error ? error.message : '格式錯誤'}`) }
  }

  if (!errors.length) {
    const productCodes = new Set(products.map((p) => p.code))
    const missing = movements.find((m) => !productCodes.has(m.product_code))
    if (missing) errors.push(`出入庫歷史使用了不存在的刀具編號「${missing.product_code}」`)
    const productions = new Set(options.filter((option) => option.option_type === 'product').map((option) => option.value))
    const activeRuns = new Set<string>()
    for (const option of options) {
      if (option.dispatch_product_code && !productions.has(option.dispatch_product_code)) errors.push(`機台「${option.value}」的派工產品不存在`)
      if (!option.active_production_run_id) continue
      if (!option.active_production_product_code || !productions.has(option.active_production_product_code)) errors.push(`機台「${option.value}」的目前加工產品不存在`)
      if (activeRuns.has(option.active_production_run_id)) errors.push(`機台「${option.value}」的目前加工輪次重複`)
      activeRuns.add(option.active_production_run_id)
    }
  }
  if (errors.length) throw new Error(errors.slice(0, 5).join('；'))

  const payload = { products, movements, production_records: productionRecords, production_options: options, machine_profiles: machineProfiles, machine_service_records: machineService,
    tool_positions: toolPositions, tool_change_records: toolChanges,
    tool_change_product_codes: toolChangeProducts, deleted_tool_change_product_codes: deletedToolChangeProducts }
  return { payload, summary: {
    products: products.length, movements: movements.length, productionRecords: productionRecords.length, options: options.length,
    machineProfiles: machineProfiles.length, machineServiceRecords: machineService.length,
    toolPositions: toolPositions?.length, toolChanges: toolChanges?.length, toolChangeProducts: toolChangeProducts?.length,
  } }
}
