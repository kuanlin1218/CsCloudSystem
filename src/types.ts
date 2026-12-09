export type MovementType = 'in' | 'out'
export type Page = 'home' | 'production-entry' | 'production-query' | 'production-tool-changes' | 'production-forecast' | 'production-settings' | 'production-delete' | 'dashboard' | 'movements' | 'stocktake' | 'products' | 'scanner' | 'scanner-settings' | 'operation-log'

export interface OperationLogEntry {
  id: string
  occurred_at: string
  actor_id: string | null
  entity: string
  operation: 'INSERT' | 'UPDATE' | 'DELETE' | 'RESTORE' | 'LOGIN' | 'LOGOUT'
  target: string
  before_data: Record<string, string | number | boolean | null> | null
  after_data: Record<string, string | number | boolean | null> | null
}
export type ProductCategory = '刀片' | '鑽銑刀' | '刀柄' | '其他'
export const PRODUCT_CATEGORIES: ProductCategory[] = ['刀片', '鑽銑刀', '刀柄', '其他']

export interface Product {
  id: string
  code: string
  barcode: string
  name: string
  specification: string
  size: string
  chipbreaker: string
  material: string
  brand: string
  supplier: string
  category: ProductCategory
  unit: string
  stock_quantity: number
  unit_price: number
  purchased_at: string | null
  notes: string
  created_at: string
  updated_at: string
}

export interface Movement {
  id: string
  product_id: string
  movement_type: MovementType
  quantity: number
  movement_date: string
  unit_price: number | null
  supplier: string
  notes: string
  stock_after: number
  request_key: string
  created_at: string
  product?: Pick<Product, 'code' | 'name' | 'unit' | 'brand'> & { barcode?: string }
}

export interface ProductInput {
  barcode: string
  specification: string
  size: string
  chipbreaker: string
  material: string
  brand: string
  supplier: string
  category: ProductCategory
  unit: string
  notes: string
  initial_quantity: number
  initial_unit_price: number
  purchased_at: string
}

export interface MovementInput {
  product_id: string
  movement_type: MovementType
  quantity: number
  movement_date: string
  unit_price: number
  supplier: string
  notes: string
  request_key: string
}

export interface StocktakeInput {
  product_id: string
  actual_quantity: number
  notes: string
  request_key: string
}

export const PRODUCTION_STAGES = { single: '成品', A: '半成品' } as const
export type ProductionStage = keyof typeof PRODUCTION_STAGES
export type StoredProductionStage = ProductionStage | 'B'

// 保留既有資料庫代碼。舊 B 工程與單工程一併計入成品。
export function productionStageOf(stage?: StoredProductionStage | null): ProductionStage {
  return stage === 'A' ? 'A' : 'single'
}

export const PRODUCTION_OVERTIME = { none: '無加班', '18:00': '6 點', '19:00': '7 點', '20:00': '8 點' } as const
export type ProductionOvertime = keyof typeof PRODUCTION_OVERTIME

export interface ProductionRecord {
  id: string
  work_date: string
  product_code: string
  process_stage?: StoredProductionStage
  machine: string
  hours: number
  minutes: number
  total_minutes: number
  quantity: number
  overtime?: ProductionOvertime
  notes: string
  created_at: string
}

export type ForecastCapacityRecord = Pick<ProductionRecord, 'work_date' | 'product_code' | 'process_stage' | 'machine' | 'quantity' | 'overtime'>

export interface ProductionInput {
  work_date: string
  product_code: string
  process_stage: ProductionStage
  machine: string
  hours: number
  minutes: number
  quantity: number
  overtime: ProductionOvertime
  notes: string
}

export type ProductionOptionType = 'product' | 'machine'

export interface ProductionOrderSettings {
  order_quantity?: number | null
  due_date?: string | null
  completed_on?: string | null
  order_locked?: boolean
  order_position?: number | null
}

export const TOOL_CHANGE_ACTIONS = { edge: '換一角', insert: '換一片' } as const
export const TOOL_CHANGE_REASONS = { A: '壽命到', B: '磨耗影響尺寸', C: '崩損', D: '其他' } as const

export interface ToolPosition {
  product_code: string
  machine: string
  tool_number: string
  insert_spec: string
  holder_spec: string
  default_life?: number | null
}

export interface ToolChangeInput {
  tool_number: string
  changed_on: string
  changed_time: string
  piece_count: number
  change_action: keyof typeof TOOL_CHANGE_ACTIONS
  reason: keyof typeof TOOL_CHANGE_REASONS
  notes: string
}

export interface ToolChangeRow extends Omit<ToolPosition, 'default_life'>, ToolChangeInput {
  created_at?: string | null
}
export type ToolChangeRecord = ToolChangeRow & { id: string }
export type ToolChangeData = { positions: ToolPosition[]; records: ToolChangeRecord[]; product_codes?: string[]; deleted_product_codes?: string[] }

export interface ProductionOption extends ProductionOrderSettings {
  id: string
  option_type: ProductionOptionType
  value: string
  created_at: string
  machine_active?: boolean
  dispatch_order_id?: string | null
  dispatch_stage?: ProductionStage | null
}

export interface MachineProfile {
  name: string
  brand: string
  model: string
  serial_number: string
  purchased_on: string | null
  started_on: string | null
  notes: string
}

export interface MachineServiceInput {
  service_date: string
  service_type: 'maintenance' | 'repair'
  description: string
  technician: string
  cost: number | null
  downtime_minutes: number | null
}

export interface MachineServiceRecord extends MachineServiceInput {
  id: string
  machine_id: string
  created_at: string
}
