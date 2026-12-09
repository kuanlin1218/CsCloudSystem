import { isDemoMode, supabase } from './supabase'
import type { MachineProfile, MachineServiceInput, ProductionOvertime, ProductionStage, StoredProductionStage, ToolChangeRow, ToolPosition } from '../types'

export interface AdminProductRow {
  code: string
  barcode: string
  category: string
  specification: string
  size: string
  chipbreaker: string
  material: string
  name?: string
  brand: string
  supplier: string
  unit: string
  stock_quantity: number
  unit_price: number
  purchased_at: string | null
  notes: string
}

export interface AdminMovementRow {
  sequence?: number
  product_code: string
  movement_type: 'in' | 'out'
  movement_date: string
  quantity: number
  unit_price: number | null
  supplier: string
  notes: string
}

export interface AdminProductionRow {
  work_date: string
  product_code: string
  process_stage?: StoredProductionStage
  production_run_id?: string | null
  machine: string
  hours: number
  minutes: number
  quantity: number
  overtime?: ProductionOvertime
  notes: string
}

export interface AdminOptionRow {
  option_type: 'product' | 'machine'
  value: string
  order_quantity?: number | null
  due_date?: string | null
  completed_on?: string | null
  order_locked?: boolean
  order_position?: number | null
  active_production_run_id?: string
  active_production_product_code?: string
  active_production_stage?: StoredProductionStage
  dispatch_product_code?: string | null
  dispatch_stage?: ProductionStage
}

export type AdminMachineProfileRow = MachineProfile & { machine_code: string; machine_active: boolean }
export type AdminMachineServiceRow = MachineServiceInput & { machine_code: string }

export interface AdminDataPayload {
  products: AdminProductRow[]
  movements: AdminMovementRow[]
  production_records: AdminProductionRow[]
  production_options: AdminOptionRow[]
  machine_profiles?: AdminMachineProfileRow[]
  machine_service_records?: AdminMachineServiceRow[]
  tool_positions?: ToolPosition[]
  tool_change_records?: ToolChangeRow[]
  tool_change_product_codes?: string[]
  deleted_tool_change_product_codes?: string[]
}

export interface AdminExportResult {
  ok: boolean
  error?: string
  exported_at?: string
  data?: AdminDataPayload
}

export interface AdminImportResult {
  ok: boolean
  error?: string
  counts?: {
    products: number
    movements: number
    production_records: number
    production_options: number
    machine_profiles?: number
    machine_service_records?: number
    tool_positions?: number
    tool_change_records?: number
    tool_change_product_codes?: number
  }
}

function requireCloud() {
  if (isDemoMode || !supabase) throw new Error('此功能只適用於已連接 Supabase 的雲端資料')
  return supabase
}

export async function exportAllAdminData(): Promise<Required<Pick<AdminExportResult, 'exported_at' | 'data'>>> {
  const client = requireCloud()
  const { data, error } = await client.rpc('admin_export_all')
  if (error) throw error
  const result = data as AdminExportResult
  if (!result?.ok || !result.data) throw new Error(result?.error || '無法匯出雲端資料')
  return { exported_at: result.exported_at || new Date().toISOString(), data: result.data }
}

export async function importAllAdminData(payload: AdminDataPayload): Promise<AdminImportResult['counts']> {
  const client = requireCloud()
  if (payload.tool_positions !== undefined || payload.tool_change_records !== undefined || payload.tool_change_product_codes !== undefined || payload.deleted_tool_change_product_codes !== undefined) {
    const { data, error } = await client.rpc('read_tool_changes')
    if (error?.code === 'PGRST202') throw new Error('請先執行 enable-tool-changes.sql，再還原含換刀資料的備份。')
    if (error) throw error
    if (payload.tool_change_product_codes !== undefined && !Array.isArray(data?.product_codes)) {
      throw new Error('請先執行 enable-tool-change-products.sql，再還原含換刀產品編號的備份。')
    }
    if (payload.deleted_tool_change_product_codes !== undefined && !Array.isArray(data?.deleted_product_codes)) {
      throw new Error('請先套用新版 enable-tool-change-products.sql，再還原含換刀產品編號狀態的備份。')
    }
    if (payload.tool_positions?.some((position) => position.default_life !== undefined)) {
      const { data: supported, error: checkError } = await client.rpc('check_tool_position_default_life')
      if (checkError?.code === 'PGRST202' || (!checkError && !supported)) {
        throw new Error('請先套用 enable-tool-position-default-life.sql，再還原含預設壽命的備份。')
      }
      if (checkError) throw checkError
    }
    if (payload.tool_change_records?.some((record) => record.created_at)) {
      const { data: supported, error: checkError } = await client.rpc('check_tool_change_created_at')
      if (checkError?.code === 'PGRST202' || (!checkError && !supported)) {
        throw new Error('請先套用 enable-tool-change-registration-time.sql，再還原含換刀登記時間的備份。')
      }
      if (checkError) throw checkError
    }
  }
  if (payload.production_options.some((option) => option.order_position != null)) {
    const { error } = await client.from('production_options').select('order_position').limit(0)
    if (error?.code === '42703' || error?.code === 'PGRST204') throw new Error('請先執行 enable-production-order-sorting.sql，再還原含訂單排序的備份。')
    if (error) throw error
  }
  if (payload.production_options.some((option) => option.order_locked)) {
    const { error } = await client.from('production_options').select('order_locked').limit(0)
    if (error?.code === '42703' || error?.code === 'PGRST204') throw new Error('請先執行 enable-production-order-lock.sql，再還原含鎖定訂單的備份。')
    if (error) throw error
  }
  if (payload.production_options.some((option) => option.dispatch_stage)) {
    const { error } = await client.from('production_options').select('dispatch_stage').limit(0)
    if (error?.code === '42703' || error?.code === 'PGRST204') throw new Error('請先執行 enable-machine-dispatch-sync.sql，再還原含派工的備份。')
    if (error) throw error
  }
  if (payload.production_records.some((record) => record.process_stage && record.process_stage !== 'single')) {
    const { error } = await client.from('production_records').select('process_stage').limit(0)
    if (error?.code === '42703' || error?.code === 'PGRST204') throw new Error('請先執行 enable-production-stages.sql，再還原含半成品或舊工程代碼的備份。')
    if (error) throw error
  }
  if (payload.production_records.some((record) => record.overtime != null)) {
    const { error } = await client.from('production_records').select('overtime').limit(0)
    if (error?.code === '42703' || error?.code === 'PGRST204') throw new Error('請先執行 enable-production-overtime.sql，再還原含加班資料的備份。')
    if (error) throw error
  }
  if (payload.production_records.some((record) => record.production_run_id) || payload.production_options.some((option) => option.active_production_run_id)) {
    const { error } = await client.from('production_options').select('active_production_run_id').limit(0)
    if (error?.code === '42703' || error?.code === 'PGRST204') throw new Error('請先執行 enable-machine-production-runs.sql，再還原含機台加工輪次的備份。')
    if (error) throw error
  }
  const args = { p_payload: payload }
  const hasMachineData = Boolean(payload.machine_profiles?.length || payload.machine_service_records?.length)
  let { data, error } = await client.rpc(hasMachineData ? 'admin_import_all_with_machine_data' : 'admin_import_all_with_operation_log', args)
  if (error?.code === 'PGRST202') {
    if (hasMachineData) throw new Error('請先執行 enable-machine-management.sql，再還原含機台資料的備份。')
    const legacyResult = await client.rpc('admin_import_all', args)
    data = legacyResult.data
    error = legacyResult.error
  }
  if (error) throw error
  const result = data as AdminImportResult
  if (!result?.ok || !result.counts) throw new Error(result?.error || '無法匯入雲端資料')
  return result.counts
}
