import fs from 'node:fs'
import path from 'node:path'
import postcss from 'postcss'

const file = path.join(process.cwd(), 'src', 'styles.css')
const css = fs.readFileSync(file, 'utf8')
const root = postcss.parse(css, { from: file })

const selectors = new Map()
let importantCount = 0
root.walkDecls((declaration) => { if (declaration.important) importantCount += 1 })
root.walkRules((rule) => {
  const contexts = []
  let insideKeyframes = false
  for (let parent = rule.parent; parent && parent.type !== 'root'; parent = parent.parent) {
    if (parent.type !== 'atrule') continue
    if (parent.name === 'keyframes') insideKeyframes = true
    else contexts.unshift(`@${parent.name} ${parent.params}`.trim())
  }
  if (insideKeyframes) return
  const context = contexts.length ? contexts.join(' > ') : '全部裝置'
  for (const selector of rule.selectors || []) {
    const key = `${context}|${selector.trim()}`
    const locations = selectors.get(key) || []
    locations.push(`src/styles.css 第 ${rule.source.start.line} 行`)
    selectors.set(key, locations)
  }
})

const duplicates = [...selectors.entries()].filter(([, locations]) => locations.length > 1)
const forbidden = []
if (/^\s*@import\b/m.test(css)) forbidden.push('src/styles.css 仍包含 @import，並非單一完整設定檔')
if (/var\(--font-size-|var\(--inventory-table-/.test(css)) forbidden.push('仍有需跨區尋找的共用字級變數')
if (/\.data-table:is\([^}]+tbody td \*/s.test(css)) forbidden.push('仍有會覆蓋個別元件的庫存表格 td * 強制規則')
if (/@media\s*\(max-width:\s*(?:760|900)px\)/.test(css)) forbidden.push('仍有平板用 760px 或 900px 響應式斷點；目前只保留 620px 手機版與 621px 以上電腦版')

const allowedFontFamilies = new Set([
  'inherit',
  'var(--font-family-site)',
  'var(--font-family-monospace)',
])
root.walkDecls('font-family', (declaration) => {
  if (allowedFontFamilies.has(declaration.value.trim())) return
  forbidden.push(`src/styles.css 第 ${declaration.source.start.line} 行使用未集中管理的 font-family：${declaration.value}`)
})

for (const requiredVariable of ['--font-family-site', '--font-family-monospace', '--font-feature-slashed-zero']) {
  if (!css.includes(requiredVariable)) forbidden.push(`缺少全站字型集中設定 ${requiredVariable}`)
}

const inventorySharedTableSelectors = new Set([
  '.data-table.movement-table tbody td',
  '.data-table.stocktake-table tbody td',
  '.data-table.product-table tbody td',
  '.movement-table th',
  '.movement-table td',
  '.stocktake-table th',
  '.stocktake-table td',
  '.product-table th',
  '.product-table td',
])
const perColumnOnlyProperties = new Set(['font-size', 'color', 'font-weight', 'line-height', 'text-align'])
root.walkRules((rule) => {
  const matchedSelectors = (rule.selectors || []).filter((selector) => inventorySharedTableSelectors.has(selector.trim()))
  if (!matchedSelectors.length) return
  rule.walkDecls((declaration) => {
    if (!perColumnOnlyProperties.has(declaration.prop)) return
    forbidden.push(`src/styles.css 第 ${declaration.source.start.line} 行仍在整張表格共用規則設定 ${declaration.prop}；請移到各欄 nth-child 設定`)
  })
})

const inheritedTableContentSelectors = new Set([
  '.quantity',
  '.tag',
  '.data-table .code',
  '.data-table .quantity',
  '.data-table small',
  '.data-table .tag',
  '.movement-table .code',
  '.movement-table .quantity',
  '.movement-table .tag',
  '.stocktake-table .code',
  '.stocktake-table .quantity',
  '.stocktake-table .tag',
  '.stocktake-table .known-price',
  '.stocktake-table .unknown-price',
])
root.walkRules((rule) => {
  const matchedSelectors = (rule.selectors || []).filter((selector) => inheritedTableContentSelectors.has(selector.trim()))
  if (!matchedSelectors.length) return
  rule.walkDecls('font-size', (declaration) => {
    if (declaration.value.trim() === 'inherit') return
    forbidden.push(`src/styles.css 第 ${declaration.source.start.line} 行的 ${matchedSelectors.join('、')} 會用 ${declaration.value} 覆蓋各欄 font-size`)
  })
})

if (duplicates.length) {
  console.error('發現同一響應式條件中的重複選擇器：')
  for (const [key, locations] of duplicates) console.error(`- ${key}：${locations.join('、')}`)
  process.exitCode = 1
}

if (forbidden.length) {
  console.error('發現不符合單一元件設定原則的內容：')
  for (const message of forbidden) console.error(`- ${message}`)
  process.exitCode = 1
}

if (!process.exitCode) {
  console.log('CSS 檢查通過：使用單一 src/styles.css，沒有同範圍重複選擇器。')
  console.log('裝置設定只有 620px 以下手機版與 621px 以上電腦版。')
  console.log('全站文字字型、數字字型與斜線 0 均由 :root 集中管理。')
  console.log('出入庫、庫存盤點與刀具資料的文字格式均由每一欄獨立管理。')
  console.log(`目前共有 ${importantCount} 個 !important。`)
}
