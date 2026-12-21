import { useCallback, useEffect, useId, useLayoutEffect, useMemo, useRef, useState, type CSSProperties, type FormEvent, type KeyboardEvent as ReactKeyboardEvent, type PointerEvent as ReactPointerEvent, type ReactNode, type RefObject } from 'react'
import { createPortal } from 'react-dom'
import type { Session, User } from '@supabase/supabase-js'
import {
  ArrowDownToLine, ArrowLeft, ArrowLeftRight, ArrowUpFromLine, Boxes, CalendarDays, ChevronDown, ChevronUp,
  Calculator, Camera, Check, Clock3, ClipboardCheck, ClipboardList, Copy, Database, Download, History, Home,
  FileSpreadsheet, FileUp, FlaskConical, ListPlus, LockKeyhole, LogOut, Menu, Pencil, Plus, QrCode, RefreshCw, Save, Search, ShieldCheck, Square, Trash2, Triangle, UserRound, WandSparkles, Wrench, X,
  Barcode,ScanBarcode,ScanLine,Factory,LayoutDashboard,Layers,DatabaseBackup,Combine,ChartColumnBig,CalendarClock,LaptopMinimal,LockKeyholeOpen,GripVertical
} from 'lucide-react'
import { dataStorage, isDemoMode, isLocalDataMode, isTestMode, supabase, TEST_MODE_KEY } from './lib/supabase'
import { isOwnerUser, OWNER_EMAIL, OWNER_USERNAME, registerOwnerPasskey, signInWithPasskey, supportsPasskeys, verifyOwnerPassword } from './lib/auth'
import { composeProductName, formatDate, formatMoney, formatNumber, formatWeekday, today, todayInTaipei } from './lib/format'
import { hasTaiwanHolidayCalendar, isTaiwanPublicHoliday, TAIWAN_HOLIDAY_CALENDAR_YEARS } from './lib/taiwanHolidays'
import { exportAllAdminData, importAllAdminData } from './lib/adminData'
import { createQrCodeDataUrl, generateUniqueToolBarcode } from './lib/barcode'
import { LoginFeedback, PhoneLoginPanel, PhoneLoginScanner } from './PhoneLogin'
import type { WorkbookPreview } from './lib/adminDataWorkbook'
import { createProduct, createProductionOption, createProductionRecord, deleteMovement, deleteProduct, deleteProductionOption, deleteProductionProductData, deleteProductionRecord, findMachineDailyOrderRecord, loadMachineProfile, loadMachineServiceRecords, loadOperationLog, loadProductChanges, loadProductMovements, loadProducts, loadProductionOptions, loadProductionRecords, loadStockMovements, registerMovement, saveCompletedProductionRecord, saveMachineProfile, saveMachineServiceRecord, saveProductionOrderSequence, setProductionOrderLocked, setStocktakeQuantity, updateInboundMovement, updateProduct, updateProductBarcode, updateProductionOrder, updateProductionRecord } from './lib/repository'
import type { ForecastCapacityRecord, MachineProfile, MachineServiceInput, MachineServiceRecord } from './types'
import { copyToolPositions, createToolChangeProduct, deleteToolChange, deleteToolChangeProduct, deleteToolPosition, loadForecastExcelRecords, loadToolChanges, saveForecastExcelOrders, saveMachineDispatch, saveToolChange, saveToolPosition, updateToolChange } from './lib/repository'
import { cleanToolChange, compareToolChangeHistory, formatToolChangeDate, formatToolChangeTime, parseToolChangeQuickLine, sameToolPositionConfig, summarizeToolLife, toolChangeCode } from './lib/toolChanges'
import { TOOL_CHANGE_ACTIONS, TOOL_CHANGE_REASONS, type ToolChangeData, type ToolChangeInput, type ToolChangeRecord, type ToolPosition } from './types'
import { PRODUCT_CATEGORIES, PRODUCTION_OVERTIME, PRODUCTION_STAGES, productionStageOf, type Movement, type MovementInput, type MovementType, type OperationLogEntry, type Page, type Product, type ProductCategory, type ProductInput, type ProductionInput, type ProductionOption, type ProductionOptionType, type ProductionOvertime, type ProductionRecord, type ProductionStage } from './types'

const blankProduct = (): ProductInput => ({
  barcode: '', specification: '', size: '', chipbreaker: '', material: '', brand: '', supplier: '',
  category: '刀片', unit: '片', notes: '', initial_quantity: 0, initial_unit_price: 0, purchased_at: today(),
})

const previousTaipeiDate = (todayDate = todayInTaipei()) => {
  const date = new Date(`${todayDate}T00:00:00Z`)
  date.setUTCDate(date.getUTCDate() - 1)
  return date.toISOString().slice(0, 10)
}

/* 庫存管理系統｜出入庫與刀具資料的紀錄時間：固定以台灣時區顯示，避免裝置時區不同。 */
const formatTaipeiRecordTime = (value: string, includeDate = false, includeSeconds = false) => {
  const date = new Date(value)
  if (!value || Number.isNaN(date.getTime())) return '—'
  const parts = new Intl.DateTimeFormat('zh-TW', {
    timeZone: 'Asia/Taipei', year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23',
  }).formatToParts(date)
  const part = (type: Intl.DateTimeFormatPartTypes) => parts.find((item) => item.type === type)?.value || ''
  const time = `${part('hour')}:${part('minute')}${includeSeconds ? `:${part('second')}` : ''}`
  return includeDate ? `${part('year')}.${part('month')}.${part('day')} ${time}` : time
}

type ForecastCapacityScope = 'all' | 'range'
const forecastOvertimeLabels = {
  all: '不限',
  none: '僅無加班',
  overtime: '僅有加班',
  '18:00': '加班到晚上 6 點',
  '19:00': '加班到晚上 7 點',
  '20:00': '加班到晚上 8 點',
} satisfies Record<'all' | 'overtime' | ProductionOvertime, string>
type ForecastOvertimeScope = keyof typeof forecastOvertimeLabels

const isForecastOvertimeScope = (value: unknown): value is ForecastOvertimeScope =>
  typeof value === 'string' && Object.hasOwn(forecastOvertimeLabels, value)

type ForecastDraft = {
  capacityScope: ForecastCapacityScope
  overtimeScope: ForecastOvertimeScope
  historyFrom: string
  historyTo: string
  startDate: string
  machineCount: number
  referenceOrderKeys: string[]
}

/* 「訂單完工預估」的「未完成輸入資料」：保存在目前瀏覽器，切換功能或重新整理後仍可還原。 */
const FORECAST_PRODUCT_STORAGE_KEY = 'cnc-production-forecast-product-v1'
const forecastDraftStorageKey = (productCode: string) => `cnc-production-forecast-draft-v1:${productCode.trim().toUpperCase()}`
const isForecastCapacityScope = (value: unknown): value is ForecastCapacityScope => value === 'all' || value === 'range'
const readForecastProductSelection = () => {
  try { return dataStorage.getItem(FORECAST_PRODUCT_STORAGE_KEY) || '' }
  catch { return '' }
}
const saveForecastProductSelection = (productCode: string) => {
  try {
    if (productCode) dataStorage.setItem(FORECAST_PRODUCT_STORAGE_KEY, productCode)
    else dataStorage.removeItem(FORECAST_PRODUCT_STORAGE_KEY)
  } catch { /* 瀏覽器禁止本機儲存時，仍維持目前畫面操作。 */ }
}
const readForecastDraft = (productCode: string): ForecastDraft | null => {
  try {
    const raw = dataStorage.getItem(forecastDraftStorageKey(productCode))
    if (!raw) return null
    const value = JSON.parse(raw) as Partial<ForecastDraft>
    const legacy = value as Partial<ForecastDraft> & { scheduleMode?: string; dailyHours?: number }
    if (!Number.isFinite(value.machineCount)) return null
    return {
      capacityScope: isForecastCapacityScope(value.capacityScope) ? value.capacityScope : legacy.scheduleMode === 'history-range' ? 'range' : 'all',
      overtimeScope: isForecastOvertimeScope(value.overtimeScope) ? value.overtimeScope : 'all',
      historyFrom: typeof value.historyFrom === 'string' ? value.historyFrom : '',
      historyTo: typeof value.historyTo === 'string' ? value.historyTo : '',
      startDate: typeof value.startDate === 'string' ? value.startDate : '',
      machineCount: Math.max(0, Number(value.machineCount)),
      referenceOrderKeys: Array.isArray(value.referenceOrderKeys) ? value.referenceOrderKeys.filter((key) => typeof key === 'string') : [],
    }
  } catch { return null }
}
const saveForecastDraft = (productCode: string, draft: ForecastDraft) => {
  try { dataStorage.setItem(forecastDraftStorageKey(productCode), JSON.stringify(draft)) }
  catch { /* 瀏覽器禁止本機儲存時，仍維持目前畫面操作。 */ }
}

/* 「訂單完工預估」的「日期排程」：以台灣本地日期運算，避免 UTC 時差造成日期提前或延後。 */
const parseLocalDate = (value: string) => {
  const [year, month, day] = value.split('-').map(Number)
  return new Date(year, month - 1, day, 12, 0, 0)
}
const localDateValue = (date: Date) => {
  const year = date.getFullYear()
  const month = String(date.getMonth() + 1).padStart(2, '0')
  const day = String(date.getDate()).padStart(2, '0')
  return `${year}-${month}-${day}`
}
const countForecastCalendarDays = (start: string, end: string) => {
  if (!end || end <= start) return 0
  const date = parseLocalDate(start)
  const lastDate = parseLocalDate(end)
  let count = 0
  while (date < lastDate) { date.setDate(date.getDate() + 1); count += 1 }
  return count
}

const PAGE_VALUES: Page[] = ['home', 'production-entry', 'production-query', 'production-tool-changes', 'production-forecast', 'production-settings', 'production-delete', 'dashboard', 'movements', 'stocktake', 'products', 'scanner', 'scanner-settings', 'operation-log']
const preventInputEnterSubmit = (event: ReactKeyboardEvent<HTMLFormElement>) => {
  if (event.key !== 'Enter' || event.nativeEvent.isComposing || !(event.target instanceof HTMLInputElement)) return
  event.preventDefault()
  event.target.blur()
}
const pageFromLocation = (): Page => {
  const value = window.location.hash.replace(/^#/, '')
  if (value === 'production-dashboard') return 'production-entry'
  return PAGE_VALUES.includes(value as Page) ? value as Page : 'home'
}
const pageUrl = (page: Page) => `${window.location.pathname}${window.location.search}#${page}`
function switchTestMode() {
  if (isTestMode) window.sessionStorage.removeItem(TEST_MODE_KEY)
  else window.sessionStorage.setItem(TEST_MODE_KEY, '1')
  // 回首頁並重載，重新選定資料來源，也清掉舊模式畫面和表單狀態。
  window.history.replaceState({ page: 'home' }, '', pageUrl('home'))
  window.location.reload()
}
const GUEST_SESSION_KEY = 'cnc-cloud-guest-mode'
const INITIAL_STOCK_NOTE = '建立時初庫存'
const isInitialStockNote = (value: string) => value === INITIAL_STOCK_NOTE || value === '建立商品時的期初庫存'

type StockModalState = { type: MovementType; productId?: string }
type AdminDeleteRequest = {
  title: string
  description: string
  execute: () => Promise<void>
  resolve: (result: boolean) => void
}

type BarcodeCameraCapabilities = MediaTrackCapabilities & {
  focusMode?: string[]
  zoom?: { min: number; max: number; step: number }
}
type BarcodeCameraConstraintSet = MediaTrackConstraintSet & {
  focusMode?: 'continuous'
  zoom?: number
}

const messageFor = (error: unknown) => error instanceof Error ? error.message : (error as { message?: string })?.message || '發生未知錯誤'

function useMediaQuery(media: string) {
  const [matches, setMatches] = useState(() => window.matchMedia(media).matches)
  useEffect(() => {
    const query = window.matchMedia(media)
    const update = () => setMatches(query.matches)
    update()
    query.addEventListener('change', update)
    return () => query.removeEventListener('change', update)
  }, [media])
  return matches
}

export default function App() {
  const [session, setSession] = useState<Session | null>(null)
  const [guestMode, setGuestMode] = useState(() => window.sessionStorage.getItem(GUEST_SESSION_KEY) === '1')
  const [authReady, setAuthReady] = useState(isLocalDataMode)
  const [authMessage, setAuthMessage] = useState('')
  const [forcePasswordSetup, setForcePasswordSetup] = useState(false)
  const autoPasskeyAvailable = useRef(!guestMode)
  const phoneLayout = useMediaQuery('(max-width: 620px), (hover: none) and (pointer: coarse)')

  useEffect(() => {
    const client = supabase
    if (!client) return
    const acceptSession = async (nextSession: Session | null) => {
      if (nextSession) autoPasskeyAvailable.current = false
      if (nextSession && !isOwnerUser(nextSession.user.id)) {
        await client.auth.signOut()
        setSession(null)
        setAuthMessage('這個帳號沒有系統使用權限')
      } else {
        if (nextSession) {
          window.sessionStorage.removeItem(GUEST_SESSION_KEY)
          setGuestMode(false)
        }
        setSession(nextSession)
      }
      setAuthReady(true)
    }
    void client.auth.getSession().then(({ data }) => acceptSession(data.session))
    const { data: listener } = client.auth.onAuthStateChange((event, nextSession) => {
      if (event === 'PASSWORD_RECOVERY') setForcePasswordSetup(true)
      if (nextSession && !isOwnerUser(nextSession.user.id)) {
        // Supabase releases its auth lock after the callback returns.
        window.setTimeout(() => { void acceptSession(nextSession) }, 0)
        return
      }
      void acceptSession(nextSession)
    })
    return () => listener.subscription.unsubscribe()
  }, [])

  const enterGuestMode = () => {
    autoPasskeyAvailable.current = false
    window.sessionStorage.setItem(GUEST_SESSION_KEY, '1')
    setAuthMessage('')
    setGuestMode(true)
  }
  const exitGuestMode = () => {
    window.sessionStorage.removeItem(GUEST_SESSION_KEY)
    window.history.replaceState({ page: 'home' }, '', pageUrl('home'))
    setGuestMode(false)
  }

  // 主畫面 PWA 只在本次開啟時自動驗證。手動登出或訪客返回登入時保留手動選擇。
  const claimAutoPasskey = useCallback(() => {
    if (!autoPasskeyAvailable.current) return false
    autoPasskeyAvailable.current = false
    return true
  }, [])

  if (isLocalDataMode) return <AuthenticatedApp session={null} />
  if (guestMode) return <AuthenticatedApp session={null} guestMode exitGuest={exitGuestMode} />
  if (!authReady) return <LoadingScreen label="正在確認安全登入狀態…" />
  const canScanPhoneLogin = phoneLayout && supportsPasskeys()
  if (!session) return <LoginScreen initialMessage={authMessage} onGuest={enterGuestMode}
    phoneLayout={phoneLayout} canScanPhoneLogin={canScanPhoneLogin} claimAutoPasskey={claimAutoPasskey} />
  if (forcePasswordSetup || session.user.user_metadata?.password_configured !== true) {
    return <PasswordSetupScreen session={session} complete={(user) => { setForcePasswordSetup(false); setSession({ ...session, user }) }} />
  }
  return <AuthenticatedApp session={session} canScanPhoneLogin={canScanPhoneLogin} />
}

function LoadingScreen({ label }: { label: string }) {
  return <main className="loading-screen"><span className="loader"/><p>{label}</p></main>
}

type LoginMethod = 'password' | 'qr' | 'reset'

function LoginScreen({ initialMessage, onGuest, phoneLayout, canScanPhoneLogin, claimAutoPasskey }: {
  initialMessage?: string; onGuest: () => void; phoneLayout: boolean; canScanPhoneLogin: boolean
  claimAutoPasskey: () => boolean
}) {
  const [method, setMethod] = useState<LoginMethod | null>(null)
  const [username, setUsername] = useState('')
  const [password, setPassword] = useState('')
  const [message, setMessage] = useState(initialMessage || '')
  const [busy, setBusy] = useState(false)
  const [resetEmail, setResetEmail] = useState('')
  const [resetMessage, setResetMessage] = useState('')
  const [resetSuccess, setResetSuccess] = useState(false)
  const [feedbackTarget, setFeedbackTarget] = useState<HTMLDivElement | null>(null)
  const formOpen = method === 'password' || method === 'reset'

  useEffect(() => { setMessage(initialMessage || '') }, [initialMessage])

  const showMethod = (next: LoginMethod | null) => {
    setMethod(next)
    setPassword('')
    setMessage('')
    setResetMessage('')
    setResetSuccess(false)
  }

  const submitPasskey = useCallback(async (automatic = false) => {
    const controller = automatic ? new AbortController() : undefined
    const timeout = controller && window.setTimeout(() => controller.abort(), 20_000)
    setBusy(true)
    try { await signInWithPasskey(controller?.signal) }
    catch (error) { if (!automatic) setMessage(messageFor(error)) }
    finally { window.clearTimeout(timeout); setBusy(false) }
  }, [])

  useEffect(() => {
    if (!phoneLayout || initialMessage || !supportsPasskeys()) return
    const standalone = window.matchMedia('(display-mode: standalone)').matches ||
      (navigator as Navigator & { standalone?: boolean }).standalone === true
    if (standalone && claimAutoPasskey()) void submitPasskey(true)
  }, [phoneLayout, claimAutoPasskey, initialMessage, submitPasskey])

  const submit = async (event: FormEvent) => {
    event.preventDefault(); setMessage('')
    const normalizedUsername = username.trim().toLowerCase()
    if (!/^[a-z0-9]+$/.test(normalizedUsername) || normalizedUsername !== OWNER_USERNAME) { setMessage('登入名稱或密碼不正確'); return }
    if (!/^\d{6,}$/.test(password)) { setMessage('密碼必須是至少 6 位數字'); return }
    setBusy(true)
    try { await verifyOwnerPassword(password) }
    catch (error) { setMessage(messageFor(error)) }
    finally { setBusy(false) }
  }

  const sendPasswordEmail = async (event: FormEvent) => {
    event.preventDefault()
    if (!supabase) return
    const normalizedEmail = resetEmail.trim().toLowerCase()
    setResetMessage(''); setResetSuccess(false)
    if (!normalizedEmail) { setResetMessage('請先輸入管理員 Email'); return }
    if (normalizedEmail !== OWNER_EMAIL.toLowerCase()) { setResetMessage('Email 與後台管理員帳號不符'); return }
    setBusy(true)
    try {
      const redirectTo = `${window.location.origin}${import.meta.env.BASE_URL}`
      const { error } = await supabase.auth.resetPasswordForEmail(normalizedEmail, { redirectTo })
      if (error) throw error
      setResetSuccess(true); setResetMessage('重設密碼郵件已寄出，請使用最新一封郵件中的連結。')
    } catch (error) { setResetMessage(messageFor(error)) }
    finally { setBusy(false) }
  }

  return <main className="auth-screen auth-login-screen auth-login-page">
    <span className="auth-grid"/>
    <section className="auth-card auth-login-card" aria-label="登入系統">
      <div className="auth-brand">
        <div className="auth-login-logo">
          <img className="auth-logo" src={`${import.meta.env.BASE_URL}icons/login-logo.png?v=5`}
            width={660} height={552} alt="詮栩公司 Logo" />
        </div>
        <p className="auth-copy">詮栩股份有限公司 Chyuan Sheu Co.,Ltd.</p>
        <h1>登入雲端系統</h1>
        <p className="auth-eyebrow">2026</p>
      </div>
      <div className="auth-login-options">
        <div className="auth-login-feedback-area" ref={setFeedbackTarget}>
          <LoginFeedback message={method === 'reset' ? resetMessage : message} success={method === 'reset' && resetSuccess} />
        </div>
        <div id="login-method-panel" className="auth-method-panel" hidden={!method}>
          {method === 'password' && <form id="login-method-form" noValidate onSubmit={submit}>
            {/* 「登入畫面」的「登入名稱輸入框」：允許桌面中文輸入法正常組字，送出時再驗證只能使用英文字母與數字。 */}
            <Field label="登入名稱" wide><input type="text" inputMode="email" pattern="[A-Za-z0-9]*" lang="en" autoCapitalize="none" autoCorrect="off" spellCheck={false} autoComplete="username" enterKeyHint="next" value={username} onChange={(event) => setUsername(event.target.value)} placeholder="輸入英文或數字登入名稱" disabled={busy}/></Field>
            <Field label="密碼" wide><input type="password" inputMode="numeric" pattern="[0-9]{6,}" autoComplete="current-password" value={password} onChange={(event) => setPassword(event.target.value.replace(/\D/g, ''))} placeholder="至少 6 位數字" disabled={busy}/></Field>
          </form>}
          {method === 'qr' && (phoneLayout
            ? canScanPhoneLogin && <PhoneLoginScanner feedbackTarget={feedbackTarget} />
            : <PhoneLoginPanel feedbackTarget={feedbackTarget} />)}
          {method === 'reset' && <form id="login-method-form" noValidate onSubmit={sendPasswordEmail}>
            <Field label="管理員 Email" wide><input type="email" inputMode="email" autoCapitalize="none" autoCorrect="off" spellCheck={false} autoComplete="email" value={resetEmail} onChange={(event) => setResetEmail(event.target.value)} placeholder="輸入後台設定的管理員 Email" disabled={busy}/></Field>
          </form>}
        </div>
        {formOpen ? <button key={method} className={`button auth-login-submit ${method === 'password' ? 'auth-password-submit' : 'auth-reset-submit'}`}
          type="submit" form="login-method-form" disabled={busy}>
          {method === 'password' ? (busy ? '正在驗證…' : '登入') : (busy ? '正在寄送…' : '寄送重設密碼郵件')}
        </button> : <button key="open-password" className="button auth-password-method" type="button"
          onClick={() => showMethod('password')} disabled={busy} aria-expanded={false} aria-controls="login-method-panel">
          <UserRound aria-hidden="true" />帳號密碼登入
        </button>}
        {supportsPasskeys() && <button className="button auth-passkey-button" type="button" onClick={() => { showMethod(null); void submitPasskey() }} disabled={busy}>
          <LockKeyhole aria-hidden="true" />使用通行密鑰登入 Face ID
        </button>}
        {(!phoneLayout || canScanPhoneLogin) && <button className="button auth-qr-button" type="button"
          onClick={() => showMethod(method === 'qr' ? null : 'qr')} disabled={busy}
          aria-expanded={method === 'qr'} aria-controls="login-method-panel">
          {phoneLayout ? <Camera aria-hidden="true" /> : <QrCode aria-hidden="true" />}
          {method === 'qr' ? '收起掃碼' : phoneLayout ? '掃描電腦登入 QR Code' : '手機掃碼登入'}
        </button>}
        <button className="button auth-guest-button" type="button" onClick={onGuest} disabled={busy}><UserRound />訪客登入</button>
        <p className="auth-guest-note">訪客僅能查看，不能編輯資料。</p>
        <button className="auth-switch" type="button" onClick={() => showMethod(method === 'reset' ? null : 'reset')} disabled={busy}
          aria-expanded={method === 'reset'} aria-controls="login-method-panel">
          {method === 'reset' ? '收起重設密碼' : '忘記密碼或尚未設定密碼'}
        </button>
      </div>
      <footer className="auth-guest-note auth-login-footer">© 2026 KUAN LIN CHEN. All rights reserved.</footer>
    </section>
  </main>
}

function PasswordSetupScreen({ session, complete }: { session: Session; complete: (user: User) => void }) {
  const [password, setPassword] = useState('')
  const [confirmation, setConfirmation] = useState('')
  const [message, setMessage] = useState('')
  const [busy, setBusy] = useState(false)

  const submit = async (event: FormEvent) => {
    event.preventDefault(); setMessage('')
    if (!/^\d{6,}$/.test(password)) { setMessage('密碼必須是至少 6 位數字'); return }
    if (password !== confirmation) { setMessage('兩次輸入的密碼不同'); return }
    if (!supabase) return
    setBusy(true)
    try {
      const { data, error } = await supabase.auth.updateUser({
        password,
        data: { ...session.user.user_metadata, username: OWNER_USERNAME, password_configured: true },
      })
      if (error) throw error
      complete(data.user)
    } catch (error) { setMessage(messageFor(error)) }
    finally { setBusy(false) }
  }

  return <main className="auth-screen">
    <span className="auth-grid"/>
    <section className="auth-card" aria-label="設定登入密碼">
      <div className="auth-brand">
        <img className="auth-logo" src={`${import.meta.env.BASE_URL}icons/login-logo.png?v=5`} alt="詮栩公司 Logo"/>
        <p className="auth-eyebrow">FIRST-TIME SECURITY SETUP</p>
        <h1>設定登入密碼</h1>
        <p className="auth-copy">登入名稱固定為 <b>{OWNER_USERNAME}</b>。請設定至少 6 位數字的新密碼。</p>
      </div>
      <form onSubmit={submit}>
        <Field label="新密碼" wide><input autoFocus type="password" inputMode="numeric" pattern="[0-9]{6,}" autoComplete="new-password" value={password} onChange={(event) => setPassword(event.target.value.replace(/\D/g, ''))} placeholder="至少 6 位數字" disabled={busy}/></Field>
        <Field label="再次輸入新密碼" wide><input type="password" inputMode="numeric" pattern="[0-9]{6,}" autoComplete="new-password" value={confirmation} onChange={(event) => setConfirmation(event.target.value.replace(/\D/g, ''))} placeholder="再次輸入相同數字密碼" disabled={busy}/></Field>
        {message && <p className="form-error">{message}</p>}
        <button className="button primary auth-submit" type="submit" disabled={busy}>{busy ? '正在安全儲存…' : '儲存密碼並進入系統'}</button>
      </form>
    </section>
  </main>
}

function usePageRows<T>(enabled: boolean, load: (signal: AbortSignal) => Promise<T[]>) {
  const [rows, setRows] = useState<T[]>([])
  const [loaded, setLoaded] = useState(false)
  const [error, setError] = useState('')
  const active = useRef(false)
  const request = useRef<{ controller: AbortController; complete: Promise<void> } | null>(null)

  const refresh = useCallback(async () => {
    if (!active.current) return
    request.current?.controller.abort()
    const controller = new AbortController()
    setError('')
    const complete = load(controller.signal).then((next) => {
      if (controller.signal.aborted) return
      setRows(next)
      setLoaded(true)
    }, (failure) => {
      if (!controller.signal.aborted) setError(messageFor(failure))
    })
    let pending = { controller, complete }
    request.current = pending
    // 掃描儲存後會立即查刀具；若即時同步接手刷新，要等最新的一批讀完。
    while (true) {
      await pending.complete
      if (!request.current || request.current === pending) return
      pending = request.current
    }
  }, [load])

  useEffect(() => {
    active.current = enabled
    if (enabled) void refresh()
    return () => {
      active.current = false
      request.current?.controller.abort()
      request.current = null
    }
  }, [enabled, refresh])

  const reset = () => {
    request.current?.controller.abort()
    request.current = null
    setRows([])
    setLoaded(false)
    setError('')
    void refresh()
  }

  return { rows, loaded, error: enabled ? error : '', refresh, reset }
}

function AuthenticatedApp({ session, guestMode = false, exitGuest, canScanPhoneLogin = false }: {
  session: Session | null; guestMode?: boolean; exitGuest?: () => void; canScanPhoneLogin?: boolean
}) {
  const [page, setPage] = useState<Page>(pageFromLocation)
  const mobileProductionForm = useMediaQuery('(max-width: 620px)')
  const [toast, setToast] = useState('')
  const [stockModal, setStockModal] = useState<StockModalState | null>(null)
  const [productModal, setProductModal] = useState<Product | { copyFrom: Product } | 'new' | null>(null)
  const [scannerBarcode, setScannerBarcode] = useState('')
  const [focusNextScan, setFocusNextScan] = useState(false)
  const [pendingBarcode, setPendingBarcode] = useState('')
  const [priceHistoryProduct, setPriceHistoryProduct] = useState<Product | null>(null)
  const [productionOptionModal, setProductionOptionModal] = useState<ProductionOptionType | null>(null)
  const [localAssignments, setLocalAssignments] = useState(readMachineAssignments)
  const [adminDataModal, setAdminDataModal] = useState(false)
  const [adminDelete, setAdminDelete] = useState<AdminDeleteRequest | null>(null)
  const [mobileNav, setMobileNav] = useState(false)
  const [phoneScannerOpen, setPhoneScannerOpen] = useState(false)
  const [realtimeConnected, setRealtimeConnected] = useState(false)
  const realtimeId = useId()
  const realtimeVersion = useRef(0)
  const copiedProduct = productModal && productModal !== 'new' && 'copyFrom' in productModal ? productModal.copyFrom : undefined
  const editingProduct = productModal && productModal !== 'new' && 'id' in productModal ? productModal : null

  const canReadOperationLog = !guestMode && isOwnerUser(session?.user.id)
  const requestedPage = page === 'scanner-settings' ? 'scanner' : page
  const activePage: Page = requestedPage === 'operation-log' && !canReadOperationLog ? 'home' : guestMode && (requestedPage === 'production-tool-changes' || requestedPage === 'production-settings' || requestedPage === 'production-delete') ? 'production-entry' : guestMode && requestedPage === 'stocktake' ? 'dashboard' : requestedPage
  const isHome = activePage === 'home'
  const isInventory = activePage === 'dashboard' || activePage === 'movements' || activePage === 'stocktake' || activePage === 'products' || activePage === 'scanner'
  const isProduction = activePage.startsWith('production-')
  const isSystem = isInventory || isProduction

  // 換刀紀錄需要刀片與刀柄選單；盤點及掃描只需要刀具清單。
  const needsProducts = (isInventory && (activePage !== 'scanner' || !guestMode)) || activePage === 'production-tool-changes'
  const needsMovements = activePage === 'dashboard' || activePage === 'movements' || activePage === 'products'
  const needsProductionRecords = isProduction && activePage !== 'production-settings'
  const productData = usePageRows(needsProducts, loadProducts)
  const movementData = usePageRows(needsMovements, loadStockMovements)
  const productionData = usePageRows(needsProductionRecords, loadProductionRecords)
  const optionData = usePageRows(isProduction, loadProductionOptions)
  const { rows: products, loaded: inventoryLoaded, refresh: refreshProducts } = productData
  const { rows: movements, refresh: refreshMovements } = movementData
  const { rows: productionRecords, refresh: refreshProductionRecords } = productionData
  const { rows: productionOptions, refresh: refreshProductionOptions } = optionData
  const loading = (needsProducts && !inventoryLoaded) || (needsMovements && !movementData.loaded)
    || (needsProductionRecords && !productionData.loaded) || (isProduction && !optionData.loaded)

  useEffect(() => {
    const queries = [
      { enabled: needsProducts, table: 'products', refresh: refreshProducts },
      { enabled: needsMovements, table: 'stock_movements', refresh: refreshMovements },
      { enabled: needsProductionRecords, table: 'production_records', refresh: refreshProductionRecords },
      { enabled: isProduction, table: 'production_options', refresh: refreshProductionOptions },
    ].filter(({ enabled }) => enabled)
    const refreshVisibleData = () => queries.forEach(({ refresh }) => void refresh())
    const onVisibilityChange = () => {
      if (document.visibilityState === 'visible') refreshVisibleData()
    }
    if (!queries.length) return

    document.addEventListener('visibilitychange', onVisibilityChange)
    const client = supabase
    const channel = client?.channel(`cnc-cloud-data-sync-${realtimeId}-${++realtimeVersion.current}`)
    let active = true
    let subscribed = false
    let timer: number | undefined
    const pending = new Set<() => Promise<void>>()
    const schedule = (...refreshes: (() => Promise<void>)[]) => {
      if (!active) return
      refreshes.forEach((refresh) => pending.add(refresh))
      window.clearTimeout(timer)
      timer = window.setTimeout(() => {
        pending.forEach((refresh) => void refresh())
        pending.clear()
      }, 180)
    }

    setRealtimeConnected(false)
    queries.forEach(({ table, refresh }) => {
      channel?.on('postgres_changes', { event: '*', schema: 'public', table }, () => {
        // 出入庫列表同時顯示關聯的刀具欄位，庫存異動則會更新刀具的數量與單價。
        if (needsMovements && (table === 'products' || table === 'stock_movements')) schedule(refreshProducts, refreshMovements)
        else schedule(refresh)
      })
    })
    channel?.subscribe((status) => {
      if (!active) return
      setRealtimeConnected(status === 'SUBSCRIBED')
      if (status !== 'SUBSCRIBED') return
      // 首次訂閱補讀派工，涵蓋初次讀取到即時連線之間的變更；重連後補讀目前頁面的資料。
      if (subscribed) schedule(...queries.map(({ refresh }) => refresh))
      else if (isProduction) schedule(refreshProductionOptions)
      subscribed = true
    })
    return () => {
      active = false
      window.clearTimeout(timer)
      document.removeEventListener('visibilitychange', onVisibilityChange)
      if (channel) void client?.removeChannel(channel)
    }
  }, [needsProducts, needsMovements, needsProductionRecords, isProduction,
    refreshProducts, refreshMovements, refreshProductionRecords, refreshProductionOptions, realtimeId])
  useEffect(() => {
    const initialPage = pageFromLocation()
    if (window.location.hash !== `#${initialPage}`) window.history.replaceState({ page: initialPage }, '', pageUrl(initialPage))
    const followBrowserHistory = () => {
      const nextPage = pageFromLocation()
      setPage(nextPage)
      setMobileNav(false)
      setPhoneScannerOpen(false)
      setStockModal(null); setProductModal(null); setScannerBarcode(''); setFocusNextScan(false); setPendingBarcode(''); setPriceHistoryProduct(null)
      setProductionOptionModal(null); setAdminDataModal(false)
      setAdminDelete((request) => { request?.resolve(false); return null })
    }
    window.addEventListener('popstate', followBrowserHistory)
    return () => window.removeEventListener('popstate', followBrowserHistory)
  }, [])
  useEffect(() => {
    if (!toast) return
    const timer = window.setTimeout(() => setToast(''), 2600)
    return () => window.clearTimeout(timer)
  }, [toast])

  const nav = (next: Page) => {
    if (guestMode && (next === 'production-tool-changes' || next === 'production-settings' || next === 'production-delete' || next === 'stocktake')) return
    if (window.location.hash !== `#${next}`) {
      window.history.pushState({ page: next, returnFromScanner: next === 'scanner' }, '', pageUrl(next))
      if (next === 'scanner') {
        setScannerBarcode('')
        setFocusNextScan(false)
      }
    }
    setPage(next)
    setMobileNav(false)
  }
  const afterSave = async (message: string, ...refreshes: (() => Promise<void>)[]) => {
    await Promise.all(refreshes.map((refresh) => refresh()))
    setToast(message)
  }
  const editProductionRecord: EditProductionRecord = async (record, input, completed, reopenCompletedOn) => {
    const refreshes = !isLocalDataMode && productionStageOf(record.process_stage) !== productionStageOf(input.process_stage)
      ? [refreshProductionRecords, refreshProductionOptions] : [refreshProductionRecords]
    if (completed || reopenCompletedOn) {
      await saveCompletedProductionRecord(input, reopenCompletedOn ? null : input.work_date, record, reopenCompletedOn)
      await afterSave(reopenCompletedOn ? '加工紀錄已更新，訂單已取消完工' : '加工紀錄已更新，訂單已登記完工',
        refreshProductionRecords, refreshProductionOptions)
      return
    }
    await updateProductionRecord(record.id, input, record)
    await afterSave('加工紀錄已更新', ...refreshes)
  }
  const removeProductionRecord = async (record: ProductionRecord) => {
    const deleted = await requestAdminDelete('刪除加工紀錄', `${formatDate(record.work_date)}・${record.product_code}・${PRODUCTION_STAGES[productionStageOf(record.process_stage)]}・${record.machine}・${record.quantity}，刪除後無法復原。`, () => deleteProductionRecord(record.id))
    if (deleted) await afterSave('所選加工紀錄已刪除', refreshProductionRecords)
    return deleted
  }
  const adjustStocktake = async (product: Product, actualQuantity: number, notes: string) => {
    if (actualQuantity === product.stock_quantity) {
      setToast(`${product.code} 盤點完成，庫存沒有差異`)
      return
    }
    await setStocktakeQuantity({ product_id: product.id, actual_quantity: actualQuantity, notes, request_key: crypto.randomUUID() })
    await afterSave(`${product.code} 的盤點數量已更新`, refreshProducts, refreshMovements)
  }
  const requestAdminDelete = (title: string, description: string, execute: () => Promise<void>) => new Promise<boolean>((resolve) => {
    setAdminDelete({ title, description, execute, resolve })
  })
  const openScanner = () => activePage === 'scanner' ? setMobileNav(false) : nav('scanner')
  const closeScanner = () => {
    if (window.history.state?.returnFromScanner) window.history.back()
    else nav('dashboard')
  }
  const showTableScrollControls = activePage === 'production-delete' || activePage === 'movements' || activePage === 'stocktake' || activePage === 'products'
  const productionOrders = useMemo(() => productionOptions.filter((option) => option.option_type === 'product'), [productionOptions])
  const lockedProductionOrderCodes = useMemo(() => new Set(productionOrders.filter((order) => order.order_locked).map((order) => productionOrderKey(order.value))), [productionOrders])
  const productionOrderListCodes = useMemo(() => [...productionOrders]
    .sort((a, b) => (a.order_position ?? Infinity) - (b.order_position ?? Infinity)
      || (Date.parse(a.created_at) || 0) - (Date.parse(b.created_at) || 0) || a.value.localeCompare(b.value, 'zh-TW'))
    .map((order) => order.value), [productionOrders])
  const productionQueryProductCodes = useMemo(() => {
    const historyCodes = [...new Set(productionRecords.map((record) => record.product_code).filter(Boolean))].sort()
    return [...new Set([...productionOrderListCodes, ...historyCodes])]
  }, [productionOrderListCodes, productionRecords])
  const productionEntryProductCodes = useMemo(() => productionOrderListCodes.filter((code) => !lockedProductionOrderCodes.has(productionOrderKey(code))), [productionOrderListCodes, lockedProductionOrderCodes])
  const machineOptions = useMemo(() => productionOptions.filter((option) => option.option_type === 'machine'), [productionOptions])
  const machineAssignments = useMemo(() => {
    if (isLocalDataMode) return localAssignments
    const orders = new Map(productionOrders.map((order) => [order.id, order]))
    const assignments: MachineAssignments = {}
    for (const machine of machineOptions) {
      if (!machine.dispatch_stage) continue
      const order = machine.dispatch_order_id ? orders.get(machine.dispatch_order_id) : undefined
      assignments[machine.id] = order ? { productCode: order.value, stage: machine.dispatch_stage } : null
    }
    return assignments
  }, [localAssignments, machineOptions, productionOrders])
  const productionMachines = useMemo(() => machineOptions.map((option) => option.value).sort(), [machineOptions])
  const activeProductionMachines = useMemo(() => machineOptions.filter((option) => option.machine_active !== false)
    .sort((left, right) => left.value.localeCompare(right.value, 'zh-TW', { numeric: true })), [machineOptions])
  const saveLocalAssignments = (changes: MachineAssignments) => {
    const next = { ...readMachineAssignments(), ...changes }
    setLocalAssignments(next)
    try { dataStorage.setItem(machineAssignmentsKey, JSON.stringify(next)) }
    catch { setToast('機台設定已更新，瀏覽器無法保存設定') }
  }
  const assignMachine = async (machine: ProductionOption, order: ProductionOption | null, stage?: ProductionStage) => {
    if (isLocalDataMode) {
      saveLocalAssignments({ [machine.id]: order && stage ? { productCode: order.value, stage } : null })
      return
    }
    await saveMachineDispatch(machine.id, order?.id ?? null, stage)
    await refreshProductionOptions()
  }
  useEffect(() => {
    if (!isLocalDataMode) return
    const sync = (event: StorageEvent) => {
      if (event.storageArea === dataStorage && (event.key === machineAssignmentsKey || event.key === null)) {
        setLocalAssignments(readMachineAssignments())
      }
    }
    window.addEventListener('storage', sync)
    return () => window.removeEventListener('storage', sync)
  }, [])
  const portalExitButton = !isLocalDataMode && <button className="portal-logout" type="button" onClick={() => guestMode ? exitGuest?.() : void supabase?.auth.signOut()}>{guestMode ? <UserRound /> : <LogOut />}{guestMode ? '返回登入' : '登出'}</button>

  return <>
    <div className={`app-shell ${isHome ? 'portal-shell' : ''} ${isSystem && !isProduction ? 'inventory-shell' : ''}${isTestMode ? ' test-mode' : ''}`}
      hidden={phoneScannerOpen}>
      {!isHome && !isSystem && portalExitButton}
      {isSystem && <aside className={`sidebar ${isProduction ? 'production-sidebar' : ''} ${mobileNav ? 'is-open' : ''}`}>
        <div className={`brand ${isProduction ? 'production-brand' : ''}`}>
          <span className="brand-mark">{isProduction? <Factory />: <><Triangle fill="currentColor" /><i /></>}</span>
          <span><strong>{isProduction ? '加工管理系統' : '庫存管理系統'}</strong><small>{isProduction ? 'PRODUCTION SYSTEM' : 'INVENTORY SYSTEM'}</small></span>
          <button className="icon-button mobile-close" onClick={() => setMobileNav(false)} aria-label="關閉選單"><X /></button>
        </div>
        <nav>
          <NavItem active={false} icon={<Home />} onClick={() => nav('home')}>系統首頁</NavItem>
          {isProduction ? <>
            <NavItem active={activePage === 'production-entry'} icon={<ChartColumnBig />} onClick={() => nav('production-entry')}>加工總覽</NavItem>
            <NavItem active={activePage === 'production-query'} icon={<Search />} onClick={() => nav('production-query')}>加工數量查詢</NavItem>
            {!guestMode && <NavItem active={activePage === 'production-tool-changes'} icon={<ClipboardList />} onClick={() => nav('production-tool-changes')}>換刀紀錄</NavItem>}
            <NavItem active={activePage === 'production-forecast'} icon={<CalendarClock />} onClick={() => nav('production-forecast')}>訂單完工預估</NavItem>
            {!guestMode && <NavItem active={activePage === 'production-settings'} icon={<Wrench />} onClick={() => nav('production-settings')}>基礎資料設定</NavItem>}
            {!guestMode && <NavItem active={activePage === 'production-delete'} icon={<Combine />} onClick={() => nav('production-delete')}>資料匯出與刪除</NavItem>}
          </> : <>
            <NavItem active={activePage === 'dashboard'} icon={<LayoutDashboard />} onClick={() => nav('dashboard')}>總覽</NavItem>
            <NavItem active={activePage === 'movements'} icon={<ArrowLeftRight />} onClick={() => nav('movements')}>出入庫</NavItem>
            {!guestMode && <NavItem active={activePage === 'stocktake'} icon={<ClipboardCheck />} onClick={() => nav('stocktake')}>庫存盤點</NavItem>}
            <NavItem active={activePage === 'products'} icon={<LaptopMinimal />} onClick={() => nav('products')}>刀具資料</NavItem>
            <NavItem active={activePage === 'scanner'} icon={guestMode ? <Wrench /> : <ScanBarcode />} onClick={openScanner}>{guestMode ? '掃描槍設定' : '掃描條碼'}</NavItem>
          </>}
        </nav>
        <div className="sidebar-foot">
          <span className="status-line">{isTestMode ? <FlaskConical /> : guestMode || isDemoMode ? <ShieldCheck /> : <Database />} {isTestMode ? '測試模式' : guestMode ? '訪客唯讀模式' : isDemoMode ? '示範模式' : realtimeConnected ? '雲端即時同步' : '雲端連線中'}</span>
          <span className="status-line"><UserRound /> {isTestMode ? '本分頁測試資料' : guestMode ? '僅供查看' : isDemoMode ? '本機示範資料' : session?.user.user_metadata?.username || OWNER_USERNAME}</span>
          {!guestMode && isOwnerUser(session?.user.id) && supportsPasskeys() && <PasskeySetup />}
          {canScanPhoneLogin && !guestMode && isOwnerUser(session?.user.id) && <button className="sidebar-phone-login" type="button"
            onClick={() => { setMobileNav(false); setPhoneScannerOpen(true) }}>
            <Camera aria-hidden="true" />掃碼登入電腦
          </button>}
          <button className="sidebar-test-mode" type="button" onClick={switchTestMode}><FlaskConical aria-hidden="true" />{isTestMode ? '離開測試模式' : '進入測試模式'}</button>
          {!isLocalDataMode && <button className="sidebar-logout" type="button" onClick={() => guestMode ? exitGuest?.() : void supabase?.auth.signOut()}>{guestMode ? <UserRound /> : <LogOut />}{guestMode ? '返回登入' : '登出系統'}</button>}
        </div>
      </aside>}

      {isSystem && mobileNav && <button className="nav-scrim" onClick={() => setMobileNav(false)} aria-label="關閉選單" />}

      <main className={`main-panel ${!isSystem ? 'wide-panel' : ''} ${isHome ? 'portal-panel' : ''}`}>
        {isSystem && <header className={`mobile-header ${isProduction ? 'production-mobile-header' : ''}`}>
          <button className="icon-button" onClick={() => setMobileNav(true)} aria-label="開啟選單"><Menu /></button>
          <strong>{isProduction ? '加工管理系統' : '庫存管理系統'}</strong>
          <span className="mobile-dot" />
        </header>}
        {isTestMode && <div className="test-mode-banner"><FlaskConical aria-hidden="true" /><span><strong>測試模式</strong>｜變更只保留在目前分頁，不會寫入雲端。</span><button className="button test-mode-exit" type="button" onClick={switchTestMode}>離開測試模式</button></div>}
        {isSystem && isDemoMode && !isTestMode && <div className="demo-banner"><ShieldCheck /> 目前是可操作的示範模式，資料儲存在這台裝置。設定 Supabase 後會自動切換為雲端模式。</div>}
        {guestMode && <div className="guest-banner"><ShieldCheck /> 訪客模式僅供查看，無法新增、修改、刪除、盤點、匯出或還原資料。</div>}
        {[
          { label: '刀具資料', ...productData },
          { label: '出入庫紀錄', ...movementData },
          { label: '加工紀錄', ...productionData },
          { label: '訂單與機台', ...optionData },
        ].filter(({ error }) => error).map(({ label, error, refresh }) =>
          <div key={label} className="error-banner" role="alert">{label}讀取失敗。{error}<button onClick={() => void refresh()}>重試</button></div>)}

        {isHome && <HomePage navigate={nav} openAdmin={() => setAdminDataModal(true)} guestMode={guestMode}
          showOperationLog={canReadOperationLog} exitButton={portalExitButton} />}
        {activePage === 'operation-log' && <OperationLogPage goHome={() => nav('home')} />}
        {activePage === 'production-entry' && <ProductionEntryPage records={productionRecords} productCodes={productionEntryProductCodes} orders={productionOrders} machines={activeProductionMachines} loading={loading} readOnly={guestMode}
          assignments={machineAssignments} allMachines={machineOptions} standaloneEditor={mobileProductionForm}
          onAssign={assignMachine}
          onReported={(result) => {
            if (result === 'reopened-only') return afterSave('訂單已取消完工', refreshProductionOptions)
            if (result === 'saved') return afterSave('已儲存加工數量', refreshProductionRecords)
            return afterSave(result === 'completed' ? '已儲存加工數量及訂單完工日期' : '已儲存加工數量，訂單已取消完工',
              refreshProductionRecords, refreshProductionOptions)
          }} onUpdateRecord={editProductionRecord} onDeleteRecord={removeProductionRecord} />}
        {activePage === 'production-query' && <ProductionQueryPage records={productionRecords} productCodes={productionQueryProductCodes} lockedCodes={lockedProductionOrderCodes} orders={productionOrders} machines={productionMachines} loading={loading} readOnly={guestMode} standaloneEditor={mobileProductionForm} onUpdateRecord={editProductionRecord} onDeleteRecord={removeProductionRecord} />}
        {activePage === 'production-forecast' && <ProductionForecastPage records={productionRecords} productCodes={productionQueryProductCodes} orders={productionOrders} loading={loading} canImport={!guestMode} />}
        {activePage === 'production-settings' && !guestMode && <ProductionSettingsPage optionsLoaded={optionData.loaded} openOption={setProductionOptionModal} confirmDelete={requestAdminDelete} />}
        {activePage === 'production-tool-changes' && !guestMode && <ToolChangesPage machines={productionMachines} inventoryProducts={products} productionRecords={productionRecords} confirmDelete={requestAdminDelete} />}
        {activePage === 'production-delete' && !guestMode && <ProductionDataManagementPage records={productionRecords} productCodes={productionQueryProductCodes} orders={productionOrders} loading={loading} onDeleteProductRecords={async (productCode, count) => {
          const deleted = await requestAdminDelete('永久刪除產品加工資料', `將刪除產品編號「${productCode}」、管理清單選項與全部 ${count} 筆加工紀錄。`, async () => {
            const cleared = isLocalDataMode ? assignmentsAfterOrderDeletion(productionRecords, machineOptions, readMachineAssignments(), productCode) : {}
            await deleteProductionProductData(productCode)
            if (Object.keys(cleared).length) saveLocalAssignments(cleared)
          })
          if (deleted) await afterSave(`${productCode} 的產品編號與全部加工紀錄已永久刪除`, refreshProductionRecords, refreshProductionOptions)
          return deleted
        }} />}
        {activePage === 'dashboard' && <Dashboard products={products} movements={movements} loading={loading} openStock={(type) => setStockModal({ type })} openScanner={openScanner} readOnly={guestMode} />}
        {activePage === 'movements' && <MovementsPage products={products} movements={movements} loading={loading} openStock={(type) => setStockModal({ type })} openScanner={openScanner} readOnly={guestMode} onDelete={async (movement) => {
          const product = movement.product || products.find((item) => item.id === movement.product_id)
          const deleted = await requestAdminDelete('刪除出入庫紀錄', `${formatDate(movement.movement_date)} 的${movement.movement_type === 'in' ? '入庫' : '出庫'}紀錄「${product?.name || ''}」。庫存會自動重新計算。`, () => deleteMovement(movement.id))
          if (deleted) await afterSave('出入庫紀錄已刪除，庫存已重新計算', refreshProducts, refreshMovements)
        }} />}
        {activePage === 'stocktake' && !guestMode && <StocktakePage products={products} loading={loading} add={() => setProductModal('new')} openScanner={openScanner} onSaved={async (count) => {
          await afterSave(`已更新 ${formatNumber(count)} 個品項的盤點數量`, refreshProducts, refreshMovements)
        }} />}
        {activePage === 'products' && <ProductsPage products={products} movements={movements} loading={loading} add={() => setProductModal('new')} edit={setProductModal} copy={(product) => setProductModal({ copyFrom: product })} openStock={(type, productId) => setStockModal({ type, productId })} openScanner={openScanner} viewHistory={setPriceHistoryProduct} readOnly={guestMode} onDelete={async (p) => {
          const deleted = await requestAdminDelete('刪除刀具資料', `將刪除 ${p.code}「${p.name}」及其全部出入庫紀錄。`, () => deleteProduct(p.id))
          if (deleted) await afterSave('商品已刪除', refreshProducts, refreshMovements)
        }} />}
        {activePage === 'scanner' && !stockModal && !productModal && !guestMode && !inventoryLoaded && <PageSkeleton />}
        {activePage === 'scanner' && !stockModal && !productModal && (guestMode || inventoryLoaded) && <BarcodeScanner key={page} products={products} initialBarcode={scannerBarcode} focusBarcode={focusNextScan} initialSettingsOpen={page === 'scanner-settings' && !focusNextScan} readOnly={guestMode} close={closeScanner} createWithBarcode={(barcode) => {
          setScannerBarcode(barcode); setFocusNextScan(false); setPendingBarcode(barcode); setProductModal('new')
        }} linkBarcode={async (productId, barcode, expectedBarcode) => {
          await updateProductBarcode(productId, barcode, expectedBarcode); await afterSave('條碼已綁定刀具', refreshProducts, refreshMovements)
        }} openStock={(type, productId, barcode) => {
          setScannerBarcode(barcode); setFocusNextScan(false); setStockModal({ type, productId })
        }} adjustStocktake={adjustStocktake} editProduct={(product, barcode) => {
          setScannerBarcode(barcode); setFocusNextScan(false); setProductModal(product)
        }} />}
      </main>

      {showTableScrollControls && <TableScrollControls key={activePage} />}

      {!guestMode && stockModal && <StockModal type={stockModal.type} initialProductId={stockModal.productId} products={products} close={() => setStockModal(null)} switchType={(type) => setStockModal((current) => current ? { ...current, type } : null)} save={async (input) => {
        await registerMovement(input)
        if (activePage === 'scanner' && input.movement_type === 'out') setFocusNextScan(true)
        setStockModal(null)
        await afterSave(input.movement_type === 'in' ? '入庫完成' : '出庫完成', refreshProducts, refreshMovements)
      }} />}
      {!guestMode && productModal && <ProductModal product={editingProduct} copyFrom={copiedProduct} products={products} inventoryLoaded={inventoryLoaded} initialBarcode={productModal === 'new' ? pendingBarcode : ''} close={() => {
        setProductModal(null); setPendingBarcode('')
      }} save={async (input) => {
        if (editingProduct) await updateProduct(editingProduct.id, input); else await createProduct(input)
        const message = editingProduct ? '商品已更新' : '商品已建立'
        if (activePage === 'scanner') {
          // 從掃描結果儲存刀具後，先更新清單，再顯示最新條碼與刀具資料。
          await afterSave(message, refreshProducts, refreshMovements)
          setScannerBarcode(input.barcode.trim())
          setProductModal(null); setPendingBarcode('')
          return
        }
        setProductModal(null); setPendingBarcode(''); await afterSave(message, refreshProducts, refreshMovements)
      }} />}
      {priceHistoryProduct && <PriceHistoryModal product={products.find((p) => p.id === priceHistoryProduct.id) ?? priceHistoryProduct} movements={movements} close={() => setPriceHistoryProduct(null)} onSave={guestMode ? undefined : async (entry, quantity, price) => {
        await updateInboundMovement(entry, quantity, price)
        await afterSave('購入紀錄已更正', refreshProducts, refreshMovements)
      }} />}
      {!guestMode && productionOptionModal && <ProductionOptionModal type={productionOptionModal} values={productionOptionModal === 'product' ? productionOrderListCodes : productionMachines} orders={productionOrders} machines={machineOptions} close={() => setProductionOptionModal(null)} onMachineSaved={() => afterSave('機台資料已更新', refreshProductionOptions)} save={async (value, settings) => {
        await createProductionOption(productionOptionModal, value, settings); await afterSave(productionOptionModal === 'product' ? '訂單已新增' : '機台已新增', refreshProductionOptions)
      }} remove={async (value) => {
        const label = productionOptionModal === 'product' ? '訂單' : '機台'
        const deleted = await requestAdminDelete(`刪除${label}`, `確定刪除${label}「${value}」？過去已登記的加工紀錄會保留。`, () => deleteProductionOption(productionOptionModal, value))
        if (deleted) await afterSave(`${label}已刪除`, refreshProductionOptions)
      }} updateOrder={productionOptionModal === 'product' ? async (currentValue, nextValue, settings) => {
        await updateProductionOrder(currentValue, nextValue, settings)
        await afterSave('訂單已更新', refreshProductionOptions, refreshProductionRecords)
      } : undefined} changeOrderLock={async (id, locked) => {
        await setProductionOrderLocked(id, locked)
        await afterSave(locked ? '訂單已鎖定' : '訂單已解鎖', refreshProductionOptions)
      }} saveOrderSequence={async (ids) => {
        await saveProductionOrderSequence(ids)
        await afterSave('訂單順序已更新', refreshProductionOptions)
      }} />}
      {!guestMode && !isTestMode && adminDataModal && <AdminDataModal close={() => setAdminDataModal(false)} afterImport={async () => {
        productData.reset(); movementData.reset(); productionData.reset(); optionData.reset()
        setToast('Excel 資料已完整匯入')
      }} />}
      {!guestMode && adminDelete && <AdminDeleteModal request={adminDelete} close={(result) => {
        adminDelete.resolve(result); setAdminDelete(null)
      }} />}
      {toast && <div className="toast"><ShieldCheck />{toast}</div>}
    </div>
    {phoneScannerOpen && <PhoneLoginScanner onClose={() => setPhoneScannerOpen(false)} />}
  </>
}

function NavItem({ active, icon, onClick, children }: { active: boolean; icon: ReactNode; onClick: () => void; children: ReactNode }) {
  return <button className={`nav-item ${active ? 'active' : ''}`} onClick={onClick}>{icon}<span>{children}</span></button>
}

function HomePage({ navigate, openAdmin, guestMode, showOperationLog, exitButton }: {
  navigate: (page: Page) => void; openAdmin: () => void; guestMode: boolean; showOperationLog: boolean;
  exitButton: ReactNode
}) {
  return <section className="page-content home-page">
    <div className="home-hero">
      <img
          className="home-company-logo"
          // src={`${import.meta.env.BASE_URL}company-logo.png`}
          src={`${import.meta.env.BASE_URL}icons/login-logo.png?v=5`}
          alt="詮栩公司 Logo"
        />
      {/* <span className="home-eyebrow">CHYUAN SHEU CNC CLOUD</span> */}
      <h1>詮 栩 雲 端 系 統</h1>
      <p>加工資訊與庫存管理整合平台</p>
    </div>
    <div className="home-section-head"><div><span>SYSTEM FUNCTIONS</span><h2>功能選擇</h2></div>{exitButton}</div>
    <div className="function-grid portal-functions">
      <FunctionCard icon={<Layers/>} title="加工管理系統" description={guestMode ? '查看加工總覽與歷史紀錄' : '加工總覽、加工登記與紀錄查詢'} tone="pink" onClick={() => navigate('production-entry')}/>
      <FunctionCard icon={<Boxes/>} title="庫存管理系統" description="刀具庫存、出入庫與價格管理" tone="green" onClick={() => navigate('dashboard')}/>
      {!isTestMode && <FunctionCard icon={<DatabaseBackup/>} title="資料備份／還原" description={guestMode ? '訪客模式無法匯出或還原資料' : '匯出或整批匯入 Supabase Excel'} tone="purple" onClick={openAdmin} disabled={guestMode} disabledLabel="管理員限定"/>}
      {showOperationLog && <FunctionCard icon={<History/>} title="操作紀錄" description="查看資料異動與登入登出" tone="yellow" onClick={() => navigate('operation-log')}/>}
    </div>
  </section>
}

const operationEntities: Record<string, string> = {
  products: '刀具', stock_movements: '出入庫紀錄', production_records: '加工紀錄', production_options: '加工選項',
  machine_profiles: '機台基本資料', machine_service_records: '機台保養維修紀錄',
  tool_positions: '換刀刀具配置', tool_change_records: '換刀紀錄', tool_change_products: '換刀產品編號',
}

const operationFields: Record<string, string> = {
  code: '編號', barcode: '條碼', name: '品名', specification: '規格', size: '尺寸', chipbreaker: '斷屑槽', material: '材質',
  brand: '廠牌', supplier: '供應商', category: '分類', unit: '單位', stock_quantity: '庫存', unit_price: '單價',
  purchased_at: '購入日期', notes: '備註', movement_type: '出入庫類型', quantity: '數量', movement_date: '出入庫日期',
  stock_after: '庫存餘額', work_date: '加工日期', product_code: '產品編號', machine: '機台', hours: '小時', minutes: '分鐘', process_stage: '加工類型',
  option_type: '選項類型', value: '選項', products: '刀具', movements: '出入庫紀錄', production_records: '加工紀錄', production_options: '加工選項',
  order_quantity: '訂單數量', due_date: '交期', completed_on: '完工日期', order_locked: '訂單鎖定', order_position: '訂單排序',
  machine_active: '機台使用中', model: '型號', serial_number: '出廠序號', purchased_on: '購入日期', started_on: '啟用日期',
  service_date: '保養維修日期', service_type: '類型', description: '處理內容', technician: '處理人員或廠商', cost: '費用', downtime_minutes: '停機分鐘',
  machine_profiles: '機台基本資料', machine_service_records: '保養維修紀錄',
  tool_number: '刀號', insert_spec: '刀片規格', holder_spec: '刀柄規格', default_life: '預設壽命（顆）', changed_on: '換刀日期', changed_time: '換刀時間',
  piece_count: '壽命（顆）', change_action: '處置方式', reason: '原因', tool_positions: '刀具配置', tool_change_records: '換刀紀錄',
  tool_change_product_codes: '換刀產品編號', is_deleted: '已刪除', auth_event_id: '驗證事件編號',
}

function displayOperationValue(value: string | number | boolean | null | undefined, field?: string) {
  if (field === 'process_stage' && (value === 'A' || value === 'B' || value === 'single')) {
    return PRODUCTION_STAGES[productionStageOf(value)]
  }
  return value == null || value === '' ? '—' : String(value)
}

function describeOperation(entry: OperationLogEntry, fields: string[]) {
  const before = entry.before_data || {}
  const after = entry.after_data || {}
  const row = entry.operation === 'DELETE' ? before : after
  const value = (key: string) => displayOperationValue(row[key], key)
  const action = { INSERT: '新增', UPDATE: '修改', DELETE: '刪除', RESTORE: '還原', LOGIN: '登入', LOGOUT: '登出' }[entry.operation]
  const changes = fields.map((key) => `${operationFields[key] || key}：${displayOperationValue(before[key], key)} → ${displayOperationValue(after[key], key)}`)
  if (entry.entity === 'tool_change_products') {
    const productAction = row.is_deleted || entry.operation === 'DELETE' ? '刪除' : entry.operation === 'UPDATE' ? '恢復' : '新增'
    return { title: `${productAction}換刀產品編號 ${entry.target}`, lines: [] }
  }
  if (entry.entity === 'tool_positions' || entry.entity === 'tool_change_records') {
    const detailKeys = entry.entity === 'tool_positions' ? ['insert_spec', 'holder_spec', 'default_life'] : ['changed_on', 'changed_time', 'piece_count', 'change_action', 'reason', 'notes']
    return {
      title: `${action}${operationEntities[entry.entity]} ${entry.target}・${value('machine')}・${value('tool_number')}`,
      lines: entry.operation === 'UPDATE' ? changes : detailKeys.map((key) => `${operationFields[key]}：${value(key)}`),
    }
  }

  if (entry.entity === 'auth') return { title: `${action}系統`, lines: [] }
  if (entry.operation === 'RESTORE') {
    return { title: '從 Excel 整批還原資料', lines: [fields.map((key) => `${operationFields[key] || key} ${value(key)} 筆`).join('、')].filter(Boolean) }
  }
  if (entry.entity === 'stock_movements') {
    const stocktake = typeof row.notes === 'string' ? row.notes.match(/^庫存盤點調整：\s*(\d+)\s*→\s*(\d+)/) : null
    const movement = stocktake ? '庫存盤點' : row.movement_type === 'in' ? '入庫' : row.movement_type === 'out' ? '出庫' : '出入庫'
    const title = entry.operation === 'INSERT' ? `為 ${entry.target} 登記${movement}` : `${action} ${entry.target} 的${movement}紀錄`
    const quantity = stocktake
      ? `盤點庫存：${stocktake[1]} → ${stocktake[2]}`
      : `${movement}數量：${value('quantity')}${row.stock_after == null ? '' : `・當時庫存餘額：${value('stock_after')}`}`
    return { title, lines: entry.operation === 'UPDATE' ? changes : [`${quantity}・紀錄日期 ${value('movement_date')}`] }
  }
  if (entry.entity === 'production_records') {
    return {
      title: `${action} ${entry.target} 的加工紀錄`,
      lines: [`加工日期 ${value('work_date')}・機台 ${value('machine')}`, ...(entry.operation === 'UPDATE' ? changes : [`加工數量：${value('quantity')}`])],
    }
  }
  if (entry.entity === 'production_options') {
    const orderDetails = [
      row.order_quantity == null ? '' : `訂單數量：${value('order_quantity')}`,
      row.due_date ? `交期：${value('due_date')}` : '',
      row.completed_on ? `完工日期：${value('completed_on')}` : '',
      row.order_locked === true ? '已鎖定' : '',
    ].filter(Boolean)
    const kind = row.option_type === 'machine' ? '加工機台' : '訂單'
    return { title: `${action}${kind} ${entry.target}`, lines: entry.operation === 'UPDATE' ? changes : orderDetails }
  }
  if (entry.entity === 'machine_service_records') {
    return {
      title: `${action} ${entry.target} 的${row.service_type === 'maintenance' ? '保養' : '維修'}紀錄`,
      lines: [`日期 ${value('service_date')}`, ...(entry.operation === 'UPDATE' ? changes : [value('description')])],
    }
  }
  if (entry.entity === 'machine_profiles') {
    return { title: `${action} ${entry.target} 的基本資料`, lines: entry.operation === 'UPDATE' ? changes : [row.name, row.brand, row.model].filter(Boolean).map(String) }
  }
  const entity = operationEntities[entry.entity] || entry.entity
  const name = entry.entity === 'products' && row.name ? `｜${value('name')}` : ''
  const details = entry.operation === 'UPDATE' ? changes : [row.stock_quantity == null ? '' : `庫存：${value('stock_quantity')} ${row.unit || ''}\u3000單價：${value('unit_price')}`].filter(Boolean)
  return { title: `${action}${entity} ${entry.target}${name}`, lines: details }
}

function OperationLogPage({ goHome }: { goHome: () => void }) {
  const [entries, setEntries] = useState<OperationLogEntry[]>([])
  const [hasMore, setHasMore] = useState(false)
  const [authIncluded, setAuthIncluded] = useState<boolean | null>(null)
  const [loading, setLoading] = useState(true)
  const [error, setError] = useState('')
  const [refreshKey, setRefreshKey] = useState(0)

  useEffect(() => {
    let cancelled = false
    setLoading(true)
    setError('')
    void loadOperationLog().then((result) => {
      if (cancelled) return
      setEntries(result.entries)
      setHasMore(result.hasMore)
      setAuthIncluded(result.authIncluded)
    }).catch((err) => {
      if (!cancelled) setError(messageFor(err))
    }).finally(() => { if (!cancelled) setLoading(false) })
    return () => { cancelled = true }
  }, [refreshKey])

  const loadMore = async () => {
    setLoading(true)
    setError('')
    try {
      const result = await loadOperationLog(entries.at(-1))
      setEntries((current) => [...current, ...result.entries])
      setHasMore(result.hasMore)
      setAuthIncluded(result.authIncluded)
    } catch (err) { setError(messageFor(err)) }
    finally { setLoading(false) }
  }

  return <section className="page-content operation-log-page">
    <PageTitle eyebrow="OPERATION LOG" title="操作紀錄" actions={<button className="button operation-log-button operation-log-home" type="button" onClick={goHome} aria-label="返回首頁"><Home aria-hidden="true" /><span>返回首頁</span></button>} />
    <div className="operation-log-header"><span>台灣時間・最新在上</span><button className="button operation-log-button operation-log-refresh" type="button" disabled={loading} onClick={() => setRefreshKey((key) => key + 1)}>重新整理</button></div>
    {error && <p className="form-error" role="alert">{error}</p>}
    {authIncluded === false && <p className="form-error">尚未接入登入登出紀錄，請套用 enable-operation-log-auth.sql。</p>}
    {loading && !entries.length && <p role="status">讀取中…</p>}
    {!loading && !error && !entries.length && <p>尚無操作紀錄。</p>}
    {entries.length > 0 && <ol className="operation-log-list">{entries.map((entry) => <OperationLogItem key={entry.id} entry={entry}/>)}</ol>}
    {hasMore && <button className="button operation-log-button" type="button" disabled={loading} onClick={() => void loadMore()}>{loading ? '讀取中…' : '載入較早紀錄'}</button>}
  </section>
}

function OperationLogItem({ entry }: { entry: OperationLogEntry }) {
  const before = entry.before_data || {}
  const after = entry.after_data || {}
  const fields = [...new Set([...Object.keys(before), ...Object.keys(after)])].filter((key) => before[key] !== after[key])
  const { title, lines } = describeOperation(entry, fields)
  const actor = isOwnerUser(entry.actor_id ?? undefined) ? OWNER_USERNAME : entry.actor_id || '系統／未識別'

  return <li className="operation-log-item">
    <details>
      <summary>
        <span className="operation-log-meta"><time dateTime={entry.occurred_at}>{formatTaipeiRecordTime(entry.occurred_at, true, true)}</time><span>操作者 {actor}</span></span>
        <strong>{title}</strong>
        {lines.length > 0 && <span className="operation-log-preview">{lines.join('\n')}</span>}
      </summary>
      <dl className="operation-log-details">
        {entry.actor_id && <div><dt>操作者 ID</dt><dd>{entry.actor_id}</dd></div>}
        {fields.map((key) => <div key={key}>
          <dt>{operationFields[key] || key}</dt>
          <dd>{entry.operation === 'UPDATE'
            ? <><span className="operation-log-value"><b>修改前</b> {displayOperationValue(before[key], key)}</span><span className="operation-log-value"><b>修改後</b> {displayOperationValue(after[key], key)}</span></>
            : displayOperationValue((entry.operation === 'DELETE' ? before : after)[key], key)}</dd>
        </div>)}
      </dl>
    </details>
  </li>
}

function PasskeySetup() {
  const [busy, setBusy] = useState(false)
  const [feedback, setFeedback] = useState({ text: '', success: false })

  const register = async () => {
    setBusy(true)
    setFeedback({ text: '', success: false })
    try {
      await registerOwnerPasskey()
      setFeedback({ text: '通行密鑰已建立。下次可在登入頁選擇「使用通行密鑰登入」。', success: true })
    } catch (error) {
      setFeedback({ text: messageFor(error), success: false })
    } finally {
      setBusy(false)
    }
  }

  return <>
    <button className="sidebar-passkey" type="button" onClick={() => void register()} disabled={busy}>
      <LockKeyhole aria-hidden="true" />{busy ? '正在設定通行密鑰…' : '設定 Face ID'}
    </button>
    {feedback.text && <p role={feedback.success ? 'status' : 'alert'} className={`sidebar-passkey-feedback ${feedback.success ? 'form-message' : 'form-error'}`}>{feedback.text}</p>}
  </>
}

const productionStages = Object.keys(PRODUCTION_STAGES) as ProductionStage[]
type EditProductionRecord = (record: ProductionRecord, input: ProductionInput, completed: boolean, reopenCompletedOn?: string) => Promise<void>
const productionStageKey = (code: string, stage: ProductionStage) => JSON.stringify([productionOrderKey(code), stage])

function getRecordedProductionStages(records: Pick<ProductionRecord, 'process_stage'>[]) {
  const recordedStages = new Set(records.map((record) => productionStageOf(record.process_stage)))
  return productionStages.filter((stage) => recordedStages.has(stage))
}

function ProductionStageOptions({ stages = productionStages }: { stages?: ProductionStage[] }) {
  return <>{stages.map((stage) => <option key={stage} value={stage}>{PRODUCTION_STAGES[stage]}</option>)}</>
}

function ProductionStageField({ stage, onChange, disabled }: { stage: ProductionStage; onChange: (stage: ProductionStage) => void; disabled?: boolean }) {
  const choiceId = useId()
  return <div className="production-field-row">
    <span id={choiceId} className="production-stage-label">加工類型</span>
    <fieldset className="production-stage-choices" aria-labelledby={choiceId} disabled={disabled}>
      {productionStages.map((value) => <label key={value}>
        <input type="radio" name={choiceId} value={value} checked={stage === value} onChange={() => onChange(value)} aria-label={PRODUCTION_STAGES[value]} />
        {PRODUCTION_STAGES[value]}
      </label>)}
    </fieldset>
  </div>
}

type ProductionCompletionDraft = { completed: boolean; reopenCompletedOn?: string }
const emptyProductionCompletion: ProductionCompletionDraft = { completed: false, reopenCompletedOn: undefined }

function toggleProductionCompletion(draft: ProductionCompletionDraft, completionDate?: string): ProductionCompletionDraft {
  if (draft.reopenCompletedOn) return emptyProductionCompletion
  if (completionDate) return { completed: false, reopenCompletedOn: completionDate }
  return { completed: !draft.completed }
}

function ProductionCompletionToggle({ selected, recorded, reopening = false, onToggle, disabled }: {
  selected: boolean; recorded: boolean; reopening?: boolean; onToggle: () => void; disabled?: boolean
}) {
  const checked = (recorded && !reopening) || selected
  const Icon = checked ? Check : Square
  return <button type="button" className="button production-completion-toggle" aria-pressed={checked}
    data-recorded={(recorded && !reopening) || undefined} disabled={disabled} onClick={onToggle}>
    <Icon aria-hidden="true" /><span>訂單完成</span>
  </button>
}

function latestProductionDayRecords(records: ProductionRecord[]) {
  // 依加工日期取最新一天，補登時間不影響判斷。
  const latestDate = records.reduce((date, record) => record.work_date > date ? record.work_date : date, '')
  return records.filter((record) => record.work_date === latestDate)
}

function groupProductionRecords(records: ProductionRecord[]) {
  const groups = new Map<string, { code: string; stage: ProductionStage; results: ProductionRecord[] }>()
  for (const record of records) {
    const code = productionOrderKey(record.product_code)
    const stage = productionStageOf(record.process_stage)
    const key = productionStageKey(code, stage)
    const group = groups.get(key)
    if (group) group.results.push(record)
    else groups.set(key, { code, stage, results: [record] })
  }
  return [...groups.values()]
}

const productionOrderKey = (code: string) => code.trim().toUpperCase()
const productionPartKey = (code: string) => productionOrderKey(code.match(/^([^<＜〈]+)[<＜〈][^>＞〉]+[>＞〉]/)?.[1] ?? code)

function getProductionOrderOptions(productCodes: string[], orders: ProductionOption[]) {
  const completedCodes = new Set(orders.filter((order) => order.completed_on).map((order) => productionOrderKey(order.value)))
  return productCodes.map((code) => {
    const completed = completedCodes.has(productionOrderKey(code))
    return { code, completed, label: completed ? `${code} 已完工` : code }
  }).sort((a, b) => Number(a.completed) - Number(b.completed))
}

function ProductionOrderSelectOptions({ productCodes, orders }: { productCodes: string[]; orders: ProductionOption[] }) {
  const options = useMemo(() => getProductionOrderOptions(productCodes, orders), [productCodes, orders])
  return <>{options.map(({ code, label }) => <option key={code} value={code}>{label}</option>)}</>
}

function machineProductionKey(machine: string, productCode: string, stage: ProductionStage) {
  return JSON.stringify([productionOrderKey(machine), productionOrderKey(productCode), stage])
}

function productStageKey(productCode: string, stage: ProductionStage) {
  return JSON.stringify([productionOrderKey(productCode), stage])
}

type MachineAssignments = Record<string, { productCode: string; stage: ProductionStage } | null>
const machineAssignmentsKey = `cnc-machine-assignments:${import.meta.env.BASE_URL}:${isDemoMode ? 'demo' : 'cloud'}`

function readMachineAssignments(): MachineAssignments {
  if (!isLocalDataMode) return {}
  try { return JSON.parse(dataStorage.getItem(machineAssignmentsKey) ?? '{}') ?? {} }
  catch { return {} }
}

function latestMachineProduction(records: ProductionRecord[]) {
  const latest = new Map<string, ProductionRecord>()
  for (const record of records) {
    const machine = productionOrderKey(record.machine)
    const previous = latest.get(machine)
    // 機台圖塊的產品與加工類型依最近加工日顯示。
    if (!previous || (record.work_date.localeCompare(previous.work_date) ||
      (Date.parse(record.created_at) || 0) - (Date.parse(previous.created_at) || 0) || record.id.localeCompare(previous.id)) > 0) {
      latest.set(machine, record)
    }
  }
  return latest
}

function assignmentsAfterOrderDeletion(records: ProductionRecord[], machines: ProductionOption[], assignments: MachineAssignments, productCode: string) {
  const latest = latestMachineProduction(records)
  const deletedCode = productionOrderKey(productCode)
  const cleared: MachineAssignments = {}
  for (const machine of machines) {
    const assignment = assignments[machine.id]
    const product = assignment === undefined ? latest.get(productionOrderKey(machine.value))?.product_code : assignment?.productCode
    if (product && productionOrderKey(product) === deletedCode) cleared[machine.id] = null
  }
  return cleared
}

function recordsVisibleInProductionOverview(records: ProductionRecord[], machines: ProductionOption[], assignments: MachineAssignments) {
  const configured = new Map(machines.map((machine) => [productionOrderKey(machine.value), assignments[machine.id]]))
  return records.filter((record) => {
    const assignment = configured.get(productionOrderKey(record.machine))
    return assignment === undefined || (assignment !== null && productionOrderKey(assignment.productCode) === productionOrderKey(record.product_code)
      && assignment.stage === productionStageOf(record.process_stage))
  })
}

function summarizeMachineProduction(records: ProductionRecord[]) {
  const totals = new Map<string, number>()
  const stageTotals = new Map<string, number>()
  for (const record of records) {
    const stage = productionStageOf(record.process_stage)
    const key = machineProductionKey(record.machine, record.product_code, stage)
    const stageKey = productStageKey(record.product_code, stage)
    totals.set(key, (totals.get(key) ?? 0) + record.quantity)
    stageTotals.set(stageKey, (stageTotals.get(stageKey) ?? 0) + record.quantity)
  }
  return { totals, stageTotals }
}

const scheduledMachineMinutes: Record<ProductionOvertime, number> = { none: 540, '18:00': 600, '19:00': 660, '20:00': 720 }
const machineUtilizationFormat = new Intl.NumberFormat('zh-TW', { style: 'percent', minimumFractionDigits: 1, maximumFractionDigits: 1 })
const machineAverageQuantityFormat = new Intl.NumberFormat('zh-TW', { maximumFractionDigits: 0 })
const machineSecondsPerPieceFormat = new Intl.NumberFormat('zh-TW', { maximumFractionDigits: 1 })
const machineAverageProductionDays = 5

function summarizeMachineDailyReports(records: ProductionRecord[], workDate: string | undefined) {
  const totals = new Map<string, { actualMinutes: number; scheduledMinutes: number }>()
  if (!workDate) return totals
  for (const record of records) {
    if (record.work_date !== workDate) continue
    const machine = productionOrderKey(record.machine)
    const previous = totals.get(machine)
    totals.set(machine, {
      actualMinutes: (previous?.actualMinutes ?? 0) + record.total_minutes,
      scheduledMinutes: Math.max(previous?.scheduledMinutes ?? 0, scheduledMachineMinutes[record.overtime ?? 'none']),
    })
  }
  return totals
}

function summarizeMachineProductionAverages(records: ProductionRecord[], workDate: string | undefined) {
  const averages = new Map<string, { quantityPerDay: number; secondsPerPiece: number | null; days: number }>()
  if (!workDate) return averages
  const totalsByMachine = new Map<string, Map<string, { quantity: number; minutes: number }>>()
  for (const record of records) {
    if (record.work_date > workDate) continue
    const machine = productionOrderKey(record.machine)
    const dailyTotals = totalsByMachine.get(machine) ?? new Map<string, { quantity: number; minutes: number }>()
    const previous = dailyTotals.get(record.work_date)
    dailyTotals.set(record.work_date, {
      quantity: (previous?.quantity ?? 0) + record.quantity,
      minutes: (previous?.minutes ?? 0) + record.total_minutes,
    })
    totalsByMachine.set(machine, dailyTotals)
  }
  for (const [machine, dailyTotals] of totalsByMachine) {
    // 電腦版圖卡使用最近有報工的日期，同日不同訂單先加總再平均。
    const recentDays = [...dailyTotals].sort(([a], [b]) => b.localeCompare(a)).slice(0, machineAverageProductionDays)
    let quantity = 0
    let minutes = 0
    for (const [, dayTotals] of recentDays) {
      quantity += dayTotals.quantity
      minutes += dayTotals.minutes
    }
    averages.set(machine, {
      quantityPerDay: quantity / recentDays.length,
      secondsPerPiece: quantity > 0 ? minutes * 60 / quantity : null,
      days: recentDays.length,
    })
  }
  return averages
}

function formatMachineWorkDuration(minutes: number) {
  const hours = Math.floor(minutes / 60)
  const remainder = minutes % 60
  return remainder ? `${formatNumber(hours)} 時 ${remainder} 分` : `${formatNumber(hours)} 時`
}

function defaultMachineWorkDate(records: ProductionRecord[], machineCode: string) {
  const todayDate = todayInTaipei()
  return records.some((record) => record.work_date === todayDate && productionOrderKey(record.machine) === machineCode)
    ? todayDate
    : previousTaipeiDate(todayDate)
}

const productionMachinePhotos = {
  vturn: { file: 'vturn20e-display.png', width: 1536, height: 1024, viewBox: '4 -8 1536 1024' },
  np20: { file: 'np20-cnc-display.png', width: 1422, height: 1106, viewBox: '19 63 1422 1106' },
}

function productionMachinePhoto(machineCode: string) {
  // 依車床本體的可見範圍校正取景中心，保留原圖比例。
  return machineCode === 'MT01' ? productionMachinePhotos.vturn : productionMachinePhotos.np20
}

type ProductionMachineSetupMode = 'assign' | 'register' | 'edit'
type ProductionReportResult = 'saved' | 'completed' | 'reopened' | 'reopened-only'

function productionBoardColumns(width: number, height: number, tileCount: number) {
  const gap = 8
  const columnLimit = Math.max(1, Math.min(tileCount, Math.floor((width + gap) / 220)))
  let columns = 1
  let bestFit = -1
  for (let candidate = 1; candidate <= columnLimit; candidate += 1) {
    const rows = Math.ceil(tileCount / candidate)
    const tileWidth = (width + gap) / candidate - gap
    const tileHeight = (height + gap) / rows - gap
    const fit = Math.min(tileWidth / 300, tileHeight / 180)
    if (fit > bestFit) {
      bestFit = fit
      columns = candidate
    }
  }
  return columns
}

function ProductionBoardOrderDetails({ order, remaining }: { order?: ProductionOption; remaining: number | null }) {
  return <span className="production-board-details">
    <span className="production-board-detail">
      <span>交期</span>
      <strong>{order?.due_date ? <time dateTime={order.due_date}>{formatDate(order.due_date)}</time> : '未設定'}</strong>
    </span>
    <span className="production-board-detail">
      {order?.completed_on ? <>
        <span>完工日期</span>
        <strong><time dateTime={order.completed_on}>{formatDate(order.completed_on)}</time></strong>
      </> : <>
        <span>本產品剩餘</span>
        <strong>{remaining === null ? '未設定' : `${formatNumber(remaining)} 顆`}</strong>
      </>}
    </span>
  </span>
}

function ProductionEntryPage({ records, productCodes, orders, machines, allMachines, loading, readOnly, assignments, standaloneEditor, onAssign, onReported, onUpdateRecord, onDeleteRecord }: {
  records: ProductionRecord[]; productCodes: string[]; orders: ProductionOption[]; machines: ProductionOption[]; loading: boolean; readOnly: boolean
  allMachines: ProductionOption[]
  assignments: MachineAssignments
  standaloneEditor: boolean
  onAssign: (machine: ProductionOption, order: ProductionOption | null, stage?: ProductionStage) => Promise<void>
  onReported: (result: ProductionReportResult) => Promise<void>
  onUpdateRecord: EditProductionRecord
  onDeleteRecord: (record: ProductionRecord) => Promise<boolean>
}) {
  const [workDate, setWorkDate] = useState(previousTaipeiDate)
  const [boardMode, setBoardMode] = useState(false)
  const [boardSize, setBoardSize] = useState({ width: 0, height: 0 })
  const boardWorkspace = useRef<HTMLDivElement>(null)
  const [setupEntry, setSetup] = useState<{ machine: ProductionOption; mode: ProductionMachineSetupMode; original?: ProductionRecord } | null>(null)
  const [report, setReport] = useState<{
    machine: ProductionOption; order?: ProductionOption; stage: ProductionStage
    configuredRecord?: { record: ProductionRecord; stage: ProductionStage }
  } | null>(null)

  const ordersByCode = useMemo(() => new Map(orders.map((order) => [productionOrderKey(order.value), order])), [orders])
  const { totals, stageTotals } = useMemo(() => summarizeMachineProduction(records), [records])
  const listedRecords = useMemo(() => recordsVisibleInProductionOverview(records, allMachines, assignments), [records, allMachines, assignments])
  const latest = useMemo(() => latestMachineProduction(listedRecords), [listedRecords])
  const latestDay = useMemo(() => {
    const dayRecords = latestProductionDayRecords(listedRecords)
    return {
      date: dayRecords[0]?.work_date,
      groups: groupProductionRecords(dayRecords).sort((a, b) => a.code.localeCompare(b.code, 'zh-TW')
        || productionStages.indexOf(a.stage) - productionStages.indexOf(b.stage)),
    }
  }, [listedRecords])
  // 總覽與看板以「綜合資訊」日期為準，依機台加總當日各訂單的工時。
  const dailyReports = useMemo(() => summarizeMachineDailyReports(records, latestDay.date), [records, latestDay.date])
  const productionAverages = useMemo(() => summarizeMachineProductionAverages(records, latestDay.date), [records, latestDay.date])
  const utilizationRanking = useMemo(() => {
    const ranked = machines.flatMap((machine) => {
      const utilization = dailyReports.get(productionOrderKey(machine.value))
      if (!utilization) return []
      const rate = utilization.actualMinutes / utilization.scheduledMinutes
      return [{ machine, rate, label: machineUtilizationFormat.format(rate) }]
    }).sort((a, b) => b.rate - a.rate || a.machine.value.localeCompare(b.machine.value, 'zh-TW', { numeric: true }))
    let place = 0
    return ranked.map((entry, index) => {
      // 排名以圖卡顯示的一位小數為準，相同百分比並列。
      if (entry.label !== ranked[index - 1]?.label) place = index + 1
      return { ...entry, place }
    })
  }, [machines, dailyReports])
  const setup = setupEntry?.machine
  const activeMachine = (setup ?? report?.machine)?.value
  const activeMachineRecords = useMemo(() => {
    if (!activeMachine) return []
    const machineCode = productionOrderKey(activeMachine)
    return records.filter((record) => productionOrderKey(record.machine) === machineCode)
      .sort((a, b) => (Date.parse(b.created_at) || 0) - (Date.parse(a.created_at) || 0) || b.id.localeCompare(a.id))
  }, [records, activeMachine])
  const reportRecords = useMemo(() => {
    if (!report) return []
    const visible = recordsVisibleInProductionOverview(activeMachineRecords, [report.machine], assignments)
    const targetId = report.configuredRecord?.record.id
    const target = targetId && activeMachineRecords.find((record) => record.id === targetId)
    return target && !visible.includes(target) ? [target, ...visible] : visible
  }, [report, activeMachineRecords, assignments])
  const reportDate = workDate || previousTaipeiDate()
  const occupiedDates = useMemo(() => {
    if (!report?.order) return new Set<string>()
    const machineCode = productionOrderKey(report.machine.value)
    const orderCode = productionOrderKey(report.order.value)
    return new Set(records.filter((record) => productionOrderKey(record.machine) === machineCode
      && productionOrderKey(record.product_code) === orderCode)
      .map((record) => record.work_date))
  }, [records, report])

  const canOpenMachine = !boardMode && !readOnly
  const MachineTile = canOpenMachine ? 'button' : 'div'
  useLayoutEffect(() => {
    if (!boardMode || !boardWorkspace.current) return
    const observer = new ResizeObserver(([{ contentRect: { width, height } }]) => {
      if (width > 0 && height > 0) setBoardSize({ width, height })
    })
    observer.observe(boardWorkspace.current)
    return () => observer.disconnect()
  }, [boardMode])
  const boardColumns = productionBoardColumns(boardSize.width, boardSize.height, machines.length + 1)
  // 機台名單先取得時，在加工總覽等待其他資料的同時載入需要的照片。
  const pendingPhotos = loading ? new Set(machines.map((machine) => productionMachinePhoto(productionOrderKey(machine.value)).file)) : null
  const boardAction = boardMode ? '返回加工總覽' : '切換到看板模式'
  return <>
  <section className="page-content production-system-page production-entry-page" data-board={boardMode || undefined}
    hidden={standaloneEditor && !readOnly && Boolean(report)}>
    {pendingPhotos && [...pendingPhotos].map((file) => <link key={file} rel="preload" as="image" href={`${import.meta.env.BASE_URL}${file}`} />)}
    <PageTitle eyebrow="PRODUCTION OVERVIEW"
      title={<button className="production-board-title" type="button" aria-label={`加工總覽，${boardAction}`} onClick={() => {
        setBoardMode((current) => !current)
        window.scrollTo(0, 0)
      }}>加工總覽</button>} />
    <div className="production-entry-workspace" ref={boardWorkspace}
      style={boardMode ? { '--production-board-columns': boardColumns } as CSSProperties : undefined}>
      {loading ? <PageSkeleton /> : <div className="production-machine-tiles" aria-label="使用中的機台與綜合資訊">
        {!machines.length && <div className="production-entry-empty"><Factory aria-hidden="true" />{readOnly ? '目前沒有使用中的機台' : '請先在機台管理新增使用中的機台'}</div>}
        {machines.map((machine) => {
          const machineCode = productionOrderKey(machine.value)
          const machinePhoto = productionMachinePhoto(machineCode)
          const recent = latest.get(machineCode)
          const assignment = assignments[machine.id]
          const productCode = assignment?.productCode ?? recent?.product_code
          const codeParts = productCode?.match(/^([^<＜〈]+)([<＜〈][^>＞〉]+[>＞〉].*)$/)
          const codeLines = codeParts ? codeParts.slice(1) : productCode ? [productCode] : []
          const order = productCode ? ordersByCode.get(productionOrderKey(productCode)) : undefined
          const orderCompleted = Boolean(order?.completed_on)
          const hasOpenDispatch = Boolean(assignment && order && !orderCompleted)
          const stage = assignment?.stage ?? productionStageOf(recent?.process_stage)
          const count = productCode ? totals.get(machineProductionKey(machine.value, productCode, stage)) ?? 0 : null
          const dailyReport = dailyReports.get(machineCode)
          const productionAverage = productionAverages.get(machineCode)
          const utilizationLabel = dailyReport ? machineUtilizationFormat.format(dailyReport.actualMinutes / dailyReport.scheduledMinutes) : '未登記'
          const stageCount = productCode ? stageTotals.get(productStageKey(productCode, stage)) ?? 0 : null
          const orderQuantity = order?.order_quantity ?? 0
          const progressPercent = stageCount !== null && orderQuantity > 0
            ? Math.max(0, Math.min(100, stageCount / orderQuantity * 100))
            : null
          const progressSummary = stageCount === null ? null
            : `目前\u00a0${formatNumber(stageCount)} / 訂單\u00a0${progressPercent === null ? '未設定' : formatNumber(orderQuantity)}`
          const remaining = stageCount !== null && orderQuantity > 0 ? Math.max(0, orderQuantity - stageCount) : null
          return <article className="production-machine-tile" key={machine.id} data-order-completed={orderCompleted || undefined}>
            <MachineTile className="production-machine-report" data-unassigned={!productCode || undefined}
              data-open-dispatch={hasOpenDispatch || undefined} aria-description={hasOpenDispatch ? '已派工' : undefined}
              type={canOpenMachine ? 'button' : undefined} onClick={canOpenMachine ? () => {
              setWorkDate(defaultMachineWorkDate(listedRecords, machineCode))
              if (!productCode) { setSetup({ machine, mode: 'assign' }); return }
              setReport({ machine, order, stage })
            } : undefined}>
              {hasOpenDispatch && (
                <svg className="production-machine-dispatch-border" aria-hidden="true" focusable="false">
                  <rect className="production-machine-dispatch-outline" x="1" y="1" rx="11" />
                  <rect className="production-machine-dispatch-light" x="1" y="1" rx="11" pathLength="100" />
                </svg>
              )}
              <span className="production-machine-tile-heading">
                <span className="production-machine-tile-photo">
                  <span className="production-machine-tile-visual">
                    <svg className="production-machine-tile-image" viewBox={machinePhoto.viewBox} aria-hidden="true" focusable="false">
                      <image href={`${import.meta.env.BASE_URL}${machinePhoto.file}`} width={machinePhoto.width} height={machinePhoto.height} />
                    </svg>
                    <strong className="production-machine-tile-name">{machine.value}</strong>
                  </span>
                </span>
                <span className="production-machine-tile-info">
                  <span className="production-machine-tile-product-details">
                    {codeLines.map((line, index) => <span key={index} className="production-machine-tile-product" title={productCode}
                      style={{ '--machine-product-length': line.length } as CSSProperties}>{line}</span>)}
                    {productCode && <span className="production-machine-tile-stage">{PRODUCTION_STAGES[stage]}{!boardMode && order?.order_locked ? '・已鎖定' : ''}</span>}
                    {(boardMode || !productCode) && <span className="production-machine-tile-status">{hasOpenDispatch ? '已派工' : '目前無派工'}</span>}
                  </span>
                  <span className="production-machine-tile-total">
                    {count !== null && <>
                      <span className="production-machine-tile-caption">本機累計</span>
                      <span className="production-machine-tile-count">
                        <strong style={{ '--machine-count-length': formatNumber(count).length } as CSSProperties}>{formatNumber(count)}</strong>
                      </span>
                    </>}
                    <span className="production-machine-tile-utilization"
                      title={dailyReport ? `加工 ${formatNumber(dailyReport.actualMinutes)} 分鐘／排定 ${formatNumber(dailyReport.scheduledMinutes)} 分鐘` : undefined}>
                      稼動率 <strong>{utilizationLabel}</strong>
                    </span>
                  </span>
                </span>
              </span>
              {(orderCompleted || progressPercent !== null || (!boardMode && stageCount !== null)) && <span className="production-machine-tile-order">
                {orderCompleted && <small className="production-machine-tile-completion">
                  訂單完成<Check size={12} aria-hidden="true" />
                </small>}
                {(!boardMode || progressPercent !== null) && <span className="production-machine-tile-progress"
                  role={boardMode ? 'progressbar' : undefined}
                  aria-label={boardMode ? '訂單進度' : undefined}
                  aria-valuenow={boardMode && progressPercent !== null ? Math.round(progressPercent) : undefined}
                  aria-valuetext={boardMode ? progressSummary ?? undefined : undefined}
                  data-progress={progressPercent === null ? undefined : progressPercent >= 100 ? 'complete' : progressPercent >= 50 ? 'halfway' : 'early'}>
                  {progressPercent !== null && <span className="production-machine-tile-progress-fill" style={{ width: `${progressPercent}%` }} aria-hidden="true" />}
                  {progressSummary && <span className="production-machine-tile-order-summary">{progressSummary}</span>}
                </span>}
              </span>}
              <span className="production-machine-daily-details">
                <span className="production-machine-daily-row">
                  <span data-field="utilization" data-unreported={!dailyReport || undefined}>
                    稼動率 <strong>{utilizationLabel}</strong>
                  </span>
                  <span data-field="work-time" data-unreported={!dailyReport || undefined} title="實際／排定工時">
                    工時 <strong>{dailyReport ? `${formatMachineWorkDuration(dailyReport.actualMinutes)}／${formatMachineWorkDuration(dailyReport.scheduledMinutes)}` : '未登記'}</strong>
                  </span>
                </span>
                <span className="production-machine-daily-row"
                  title={productionAverage ? `最近 ${productionAverage.days} 個加工日（最多 ${machineAverageProductionDays} 日）。單顆秒數為總報工時間除以總顆數。` : undefined}>
                  <span data-field="average-output" data-unreported={!productionAverage || undefined}>
                    平均產量 <strong>{productionAverage ? `${machineAverageQuantityFormat.format(productionAverage.quantityPerDay)} 顆／日` : '未登記'}</strong>
                  </span>
                  <span data-field="seconds-per-piece" data-unreported={productionAverage?.secondsPerPiece == null || undefined}>
                    單顆 <strong>{productionAverage?.secondsPerPiece != null ? `${machineSecondsPerPieceFormat.format(productionAverage.secondsPerPiece)} 秒` : '—'}</strong>
                  </span>
                </span>
              </span>
              {boardMode && productCode && <ProductionBoardOrderDetails order={order} remaining={remaining} />}
            </MachineTile>
          </article>
        })}
        <section className="production-machine-report production-entry-latest" aria-labelledby="production-entry-latest-title">
          <header>
            <h2 id="production-entry-latest-title">綜合資訊</h2>
            {latestDay.date && <time dateTime={latestDay.date}>{formatDate(latestDay.date)}</time>}
          </header>
          <div className="production-entry-latest-quantity">
            <h3>最近加工數量</h3>
            {latestDay.groups.length ? <ul>
              {latestDay.groups.map(({ code, stage, results }) => <li key={productionStageKey(code, stage)}>
                <span className="production-entry-latest-product">
                  <span className="production-entry-latest-code" title={code}>{code}</span>
                  <small>{PRODUCTION_STAGES[stage]}</small>
                </span>
                <strong>{formatNumber(calculateProductionTotals(results).totalQuantity)}</strong>
              </li>)}
            </ul> : <p>尚無加工紀錄</p>}
          </div>
          <div className="production-entry-utilization-ranking">
            <h3>稼動率排名</h3>
            {utilizationRanking.length ? <ol>
              {utilizationRanking.map(({ machine, rate, label, place }) => {
                const fillPercent = Math.min(100, rate * 100)
                return <li key={machine.id}>
                  <span>{place}. {machine.value}</span>
                  <span className="production-entry-utilization-track" role="progressbar"
                    aria-label={`${machine.value} 稼動率`} aria-valuenow={fillPercent} aria-valuetext={label}>
                    <span style={{ width: `${fillPercent}%` }} />
                  </span>
                  <strong>{label}</strong>
                </li>
              })}
            </ol> : <p>尚無稼動率資料</p>}
          </div>
        </section>
      </div>}
    </div>
    {!readOnly && setupEntry && setup && <ProductionMachineSetup key={setup.id} machine={setup} recent={latest.get(productionOrderKey(setup.value))}
      assignment={assignments[setup.id]} original={setupEntry.original} records={activeMachineRecords} date={reportDate}
      orders={orders} productCodes={productCodes} mode={setupEntry.mode}
      close={() => setSetup(null)} onClear={async () => {
        await onAssign(setup, null)
        setSetup(null)
      }} onNewDispatch={async (stage, order) => {
        await onAssign(setup, order, stage)
        setSetup(null)
      }} onSelect={async (stage, order, record) => {
        await onAssign(setup, order, stage)
        if (record) {
          setWorkDate(record.work_date)
          setReport({ machine: setup, order, stage, configuredRecord: { record, stage } })
        } else if (setupEntry.mode !== 'assign') {
          setReport({ machine: setup, order, stage })
        }
        setSetup(null)
      }} />}
  </section>
    {!readOnly && report && <ProductionMachineReport key={report.configuredRecord?.record.id ?? report.machine.id} {...report} standalone={standaloneEditor}
      ordersByCode={ordersByCode} records={reportRecords} occupiedDates={occupiedDates} initialDate={reportDate}
      available={machines.some((machine) => machine.id === report.machine.id && machine.value === report.machine.value)
        && orders.some((order) => order.id === report.order?.id && order.value === report.order?.value && !order.order_locked)
        && (assignments[report.machine.id] === undefined || (
          assignments[report.machine.id]?.productCode === report.order?.value && assignments[report.machine.id]?.stage === report.stage
        ))}
      close={() => setReport(null)} onChoose={(date, original) => {
        if (date) setWorkDate(date)
        setSetup({ machine: report.machine, mode: original ? 'edit' : 'register', original })
        setReport(null)
      }}
      onSaved={async (date, result) => { if (date) setWorkDate(date); await onReported(result); setReport(null) }}
      onUpdateRecord={async (record, input, completed, reopenCompletedOn) => {
        await onUpdateRecord(record, input, completed, reopenCompletedOn)
        const assignment = assignments[report.machine.id]
        const order = ordersByCode.get(productionOrderKey(input.product_code))
        if (isLocalDataMode && assignment && order && productionOrderKey(assignment.productCode) === productionOrderKey(record.product_code)
          && assignment.stage === productionStageOf(record.process_stage)) {
          await onAssign(report.machine, order, productionStageOf(input.process_stage))
        }
        setWorkDate(input.work_date)
        setReport(null)
      }}
      onDeleteRecord={onDeleteRecord} />}
  </>
}

function ProductionMachineSetup({ machine, recent, assignment, original, records, date, orders, productCodes, mode, close, onClear, onNewDispatch, onSelect }: {
  machine: ProductionOption; recent?: ProductionRecord; orders: ProductionOption[]; productCodes: string[]
  assignment?: MachineAssignments[string]
  original?: ProductionRecord
  records: ProductionRecord[]
  date: string
  mode: ProductionMachineSetupMode
  close: () => void; onClear: () => Promise<void>
  onNewDispatch: (stage: ProductionStage, order: ProductionOption) => Promise<void>
  onSelect: (stage: ProductionStage, order: ProductionOption, record?: ProductionRecord) => Promise<void>
}) {
  const currentProduct = original?.product_code ?? assignment?.productCode ?? recent?.product_code ?? ''
  const [productCode, setProductCode] = useState(currentProduct)
  const saveOnly = mode === 'assign'
  const recordForProduct = (code: string) => {
    if (saveOnly || !code) return undefined
    const key = productionOrderKey(code)
    const matching = records.filter((item) => productionOrderKey(item.product_code) === key)
    return matching.find((item) => item.id === original?.id) ?? matching.find((item) => item.work_date === date)
      ?? latestMachineProduction(matching).get(productionOrderKey(machine.value))
  }
  const record = recordForProduct(productCode)
  const [stage, setStage] = useState<ProductionStage>(() => productionStageOf(record?.process_stage ?? assignment?.stage ?? recent?.process_stage))
  const selected = orders.find((order) => !order.order_locked && productionOrderKey(order.value) === productionOrderKey(productCode))
  const optionCodes = productCode && !selected ? [...productCodes, productCode] : productCodes
  const newOrder = selected && !record && !selected.completed_on
    && productionOrderKey(selected.value) !== productionOrderKey(currentProduct) ? selected : undefined
  const edit = mode === 'edit' || Boolean(record)
  const canSubmit = Boolean(selected) && (!edit || Boolean(record))
  const [pending, setPending] = useState(false)
  const [error, setError] = useState('')
  const save = async (action: () => Promise<void>) => {
    if (pending) return
    setPending(true)
    setError('')
    try { await action() }
    catch (failure) { setError(messageFor(failure)) }
    finally { setPending(false) }
  }

  return <Modal title="加工設定" size="production-machine-dialog" close={() => { if (!pending) close() }}>
    <form className="production-machine-modal-form production-record-form" onSubmit={(event) => {
      event.preventDefault()
      if (canSubmit && selected) void save(() => onSelect(stage, selected, record))
    }}>
      <div className="production-machine-dialog-body">
        <div className="production-machine-report-context"><strong>{machine.value}</strong><span>{record?.product_code ?? (saveOnly ? '選擇派工產品與加工類型' : '選擇本次登記的產品與加工類型')}</span></div>
        <Field label="加工產品"><select disabled={pending} value={selected?.value ?? productCode} onChange={(event) => {
          const value = event.target.value
          if (!value) { void save(onClear); return }
          setProductCode(value)
          setStage(productionStageOf(recordForProduct(value)?.process_stage))
        }}>
          <option value="">請選擇加工產品</option>
          <ProductionOrderSelectOptions productCodes={optionCodes} orders={orders} />
        </select></Field>
        <ProductionStageField stage={stage} onChange={(value) => { if (!pending) setStage(value) }} />
        {error && <p className="form-error" role="alert">{error}</p>}
      </div>
      <div className="production-machine-dialog-footer">
        <button className="button primary" type="submit" disabled={pending || !canSubmit}>
          {pending ? '儲存中…' : saveOnly ? '儲存' : edit ? '繼續編輯' : '繼續登記'}
        </button>
        {!saveOnly && <button className="button production-machine-new-dispatch" type="button" disabled={pending || !newOrder}
          onClick={() => { if (newOrder) void save(() => onNewDispatch(stage, newOrder)) }}>新派工</button>}
        <button className="button production-machine-cancel" type="button" disabled={pending} onClick={close}>取消</button>
      </div>
    </form>
  </Modal>
}

function machineReportDraft(record?: ProductionRecord) {
  return {
    original: record, hours: record?.hours ?? null, minutes: record?.minutes ?? null,
    overtime: record ? record.overtime ?? 'none' : readProductionOvertimeSelection(),
    quantity: record ? String(record.quantity) : '', notes: record?.notes ?? '', ...emptyProductionCompletion,
  }
}

const productionOvertimeChoices = Object.keys(PRODUCTION_OVERTIME) as ProductionOvertime[]
const productionOvertimeStorageKey = 'cnc-production-report-overtime-v1'

function readProductionOvertimeSelection(): ProductionOvertime {
  try {
    const saved = dataStorage.getItem(productionOvertimeStorageKey)
    return productionOvertimeChoices.find((value) => value === saved) ?? 'none'
  } catch { return 'none' }
}

function ProductionOvertimeField({ value, disabled, onChange }: { value: ProductionOvertime; disabled: boolean; onChange: (value: ProductionOvertime) => void }) {
  const labelId = useId()
  return <div className="production-field-row">
    <span id={labelId} className="production-stage-label">加班</span>
    <div className="production-overtime-choices" role="group" aria-labelledby={labelId}>
      {productionOvertimeChoices.map((choice) => <button key={choice} type="button" className="button production-overtime-choice"
        data-overtime={choice} aria-label={choice === 'none' ? undefined : `加班到晚上 ${PRODUCTION_OVERTIME[choice]}`}
        aria-pressed={value === choice} disabled={disabled} onClick={() => onChange(choice)}>{PRODUCTION_OVERTIME[choice]}</button>)}
    </div>
  </div>
}

function ProductionMachineReport({ machine, order, stage, configuredRecord, ordersByCode, records, occupiedDates, initialDate, available, standalone, close, onChoose, onSaved, onUpdateRecord, onDeleteRecord }: {
  machine: ProductionOption; order?: ProductionOption; stage: ProductionStage; records: ProductionRecord[]
  ordersByCode: ReadonlyMap<string, ProductionOption>
  occupiedDates: Set<string>
  standalone: boolean
  configuredRecord?: { record: ProductionRecord; stage: ProductionStage }
  initialDate: string; available: boolean; close: () => void; onChoose: (date: string, original?: ProductionRecord) => void
  onSaved: (date: string, result: ProductionReportResult) => Promise<void>
  onUpdateRecord: EditProductionRecord
  onDeleteRecord: (record: ProductionRecord) => Promise<boolean>
}) {
  const targetRecord = configuredRecord?.record
  const [date, setDate] = useState(targetRecord?.work_date ?? initialDate)
  const recordOnDate = (value: string) => {
    const configured = targetRecord && records.find((record) => record.id === targetRecord.id && record.work_date === value)
    return configured ?? records.find((record) => record.work_date === value)
  }
  const [draft, setDraft] = useState(() => machineReportDraft(
    targetRecord ? records.find((record) => record.id === targetRecord.id) ?? targetRecord : recordOnDate(initialDate),
  ))
  const [calculator, setCalculator] = useState(false)
  const [error, setError] = useState('')
  const [pending, setPending] = useState<'save' | 'delete' | null>(null)
  const busy = useRef(false)
  const { original, hours, minutes, quantity, notes, overtime, completed, reopenCompletedOn } = draft
  const dateOccupied = !original && occupiedDates.has(date)
  const productCode = original?.product_code ?? order?.value
  const currentOrder = productCode ? ordersByCode.get(productionOrderKey(productCode)) : undefined
  const completionDate = currentOrder?.completed_on ?? undefined
  const completionRecorded = Boolean(completionDate)
  const markCompleted = completed && !completionRecorded && !reopenCompletedOn
  const reopenOnly = Boolean(reopenCompletedOn && !original && hours === null && minutes === null && !quantity && !notes.trim())
  const configuredStage = configuredRecord && targetRecord?.id === original?.id ? configuredRecord.stage : undefined
  const selectedStage = original ? configuredStage ?? productionStageOf(original.process_stage) : stage
  const totalMinutes = (hours ?? 0) * 60 + (minutes ?? 0)

  const selectOvertime = (selection: ProductionOvertime) => {
    setDraft((current) => ({ ...current, overtime: selection }))
    if (original) return
    try { dataStorage.setItem(productionOvertimeStorageKey, selection) }
    catch { /* 瀏覽器禁止本機儲存時，仍可操作目前表單的加班選擇。 */ }
  }

  const loadDraft = (record?: ProductionRecord) => {
    setDraft(machineReportDraft(record))
    setError('')
  }

  const changeDate = (value: string) => {
    setDate(value)
    loadDraft(recordOnDate(value))
  }

  const submit = async (event: FormEvent) => {
    event.preventDefault()
    if (busy.current || (dateOccupied && !reopenOnly)) return
    const amount = Number(quantity)
    if (!date && !reopenOnly) { setError('請選擇加工日期'); return }
    if ((!original && !available && !reopenOnly) || !productCode) { setError('請先選擇可登記的產品與加工類型'); return }
    if (!reopenOnly && totalMinutes <= 0) { setError('加工時間必須大於 0 分鐘'); return }
    if (!reopenOnly && (!Number.isInteger(amount) || amount < 1 || amount > 2147483647)) { setError('請輸入有效的正整數數量'); return }
    if (markCompleted && date > todayInTaipei()) { setError('完工日期不能晚於今天'); return }

    const input: ProductionInput = {
      work_date: date, machine: productionOrderKey(machine.value), product_code: productionOrderKey(productCode),
      process_stage: selectedStage, hours: hours ?? 0, minutes: minutes ?? 0, quantity: amount, overtime, notes,
    }
    busy.current = true
    setPending('save')
    setError('')
    try {
      if (reopenOnly) {
        await saveCompletedProductionRecord({ product_code: input.product_code }, null, undefined, reopenCompletedOn)
        await onSaved(date, 'reopened-only')
        return
      }
      if (original) {
        await onUpdateRecord(original, input, markCompleted, reopenCompletedOn)
        return
      }
      const existing = await findMachineDailyOrderRecord(input)
      if (existing) { setError('此機台當天已有這筆訂單的加工紀錄，請重新開啟圖塊帶入後編輯。'); return }
      if (reopenCompletedOn) await saveCompletedProductionRecord(input, null, undefined, reopenCompletedOn)
      else if (markCompleted) await saveCompletedProductionRecord(input, date)
      else await createProductionRecord(input)
      await onSaved(date, reopenCompletedOn ? 'reopened' : markCompleted ? 'completed' : 'saved')
    } catch (failure) { setError(messageFor(failure)) }
    finally { busy.current = false; setPending(null) }
  }

  const remove = async () => {
    if (!original || busy.current) return
    busy.current = true
    setPending('delete')
    setError('')
    try {
      if (await onDeleteRecord(original)) {
        loadDraft(records.find((record) => record.work_date === date && record.id !== original.id))
      }
    } catch (failure) { setError(messageFor(failure)) }
    finally { busy.current = false; setPending(null) }
  }

  const calculatorDialog = calculator && <ProductionTimeCalculatorModal initialHours={hours ?? 0} initialMinutes={minutes ?? 0} close={() => setCalculator(false)}
    apply={(nextHours, nextMinutes) => { setDraft((current) => ({ ...current, hours: nextHours, minutes: nextMinutes })); setCalculator(false) }} />
  if (calculator && !standalone) return calculatorDialog

  return <ProductionEditor title={original ? '編輯加工登記' : '加工登記'} standalone={standalone} close={() => { if (!busy.current) close() }}>
    <form className="production-machine-modal-form production-record-form" onSubmit={submit} onKeyDown={(event) => {
      if (event.key === 'Enter' && !event.nativeEvent.isComposing && event.target instanceof HTMLInputElement) {
        const next = event.target.dataset.reportNext
        if (next) {
          event.preventDefault()
          document.getElementById(next)?.focus()
          return
        }
      }
      preventInputEnterSubmit(event)
    }} noValidate>
      <div className="production-machine-dialog-body">
        <div className="production-machine-report-context">
          <strong>{machine.value}</strong>
          {productCode && <span>{productCode}・{PRODUCTION_STAGES[selectedStage]}</span>}
        </div>
        <Field label="加工日期"><input type="date" value={date} required disabled={Boolean(pending)} onChange={(event) => changeDate(event.target.value)} /></Field>
        {dateOccupied && !reopenOnly && <p className="form-error" role="alert">此機台當天已有這筆訂單的加工紀錄，請選擇其他日期。既有紀錄可從加工數量查詢編輯。</p>}
        <ProductionDurationFields
          hoursInput={<input aria-label="加工時數" inputMode="numeric" enterKeyHint="next" data-report-next="machine-report-minutes" maxLength={2} value={hours ?? ''} disabled={Boolean(pending)} onChange={(event) => {
            const digits = event.target.value.replace(/[^0-9]/g, '')
            setDraft((current) => ({ ...current, hours: digits ? Number(digits) : null }))
          }} />}
          minutesInput={<input id="machine-report-minutes" aria-label="加工分鐘" inputMode="numeric" enterKeyHint="next" data-report-next="machine-report-quantity" maxLength={2} value={minutes ?? ''} disabled={Boolean(pending)} onChange={(event) => {
            const digits = event.target.value.replace(/[^0-9]/g, '')
            const value = Number(digits)
            setDraft((current) => ({ ...current, hours: value >= 60 ? (current.hours ?? 0) + Math.floor(value / 60) : current.hours,
              minutes: digits ? value % 60 : null }))
          }} />}
          totalMinutes={totalMinutes}
        />
        <Field label="數量"><input id="machine-report-quantity" className="production-report-quantity" type="number" inputMode="numeric" enterKeyHint="done" min="1" step="1" required disabled={Boolean(pending)} value={quantity} onChange={(event) => {
          setDraft((current) => ({ ...current, quantity: event.target.value }))
        }} /></Field>
        <ProductionOvertimeField value={overtime} disabled={Boolean(pending)} onChange={selectOvertime} />
        <Field label="備註"><textarea rows={2} value={notes} disabled={Boolean(pending)} onChange={(event) => {
          setDraft((current) => ({ ...current, notes: event.target.value }))
        }} /></Field>
        <div className="production-entry-row-actions">
          <div className="production-entry-record-actions">
            {original && <button className="button danger" type="button" aria-label="刪除加工紀錄" title="刪除加工紀錄"
              disabled={Boolean(pending)} onClick={() => void remove()}><Trash2 aria-hidden="true" /></button>}
            <button className="button secondary production-entry-setup-button" type="button" aria-label="加工設定" title="加工設定"
              disabled={Boolean(pending)} onClick={() => onChoose(date, original)}><Wrench aria-hidden="true" /></button>
          </div>
          <div className="production-entry-report-tools">
            <ProductionCompletionToggle selected={completed} recorded={completionRecorded}
              reopening={Boolean(reopenCompletedOn)} disabled={Boolean(pending)}
              onToggle={() => setDraft((current) => ({ ...current, ...toggleProductionCompletion(current, completionDate) }))} />
            <button className="button secondary" type="button" disabled={Boolean(pending)} onClick={() => setCalculator(true)}>工時計算</button>
          </div>
        </div>
        {error && <p className="form-error" role="alert">{error}</p>}
      </div>
      <div className="production-machine-dialog-footer">
        <button className="button primary" type="submit" disabled={Boolean(pending) || (!reopenOnly && (dateOccupied || (!original && !available)))}>
          {pending === 'save' ? '儲存中…' : reopenOnly ? '儲存狀態' : original ? '儲存修改' : '儲存登記'}
        </button>
        <button className="button production-machine-cancel" type="button" disabled={Boolean(pending)} onClick={close}>取消</button>
      </div>
    </form>
    {calculatorDialog}
  </ProductionEditor>
}

function ProductionDurationFields({ hoursInput, minutesInput, totalMinutes }: { hoursInput: ReactNode; minutesInput: ReactNode; totalMinutes: number }) {
  return <div className="time-entry-panel">
    <div className="duration-fields">
      <span className="entry-time-label">加工時間</span>
      <label>{hoursInput}<span aria-hidden="true">時</span></label>
      <label>{minutesInput}<span aria-hidden="true">分</span></label>
      <div><span>總時間</span><strong>{formatNumber(totalMinutes)} 分鐘</strong></div>
    </div>
  </div>
}

type ProductionQueryMode = 'range' | 'latest' | 'all'

/* 「加工數量查詢」與「資料匯出與刪除」共用的加工統計，數值與下載 Excel 的合計欄位一致。 */
function calculateProductionTotals(records: ProductionRecord[]) {
  const totalQuantity = records.reduce((sum, record) => sum + record.quantity, 0)
  const totalMinutes = records.reduce((sum, record) => sum + record.total_minutes, 0)
  const totalDays = new Set(records.map((record) => record.work_date)).size
  return {
    totalQuantity,
    totalMinutes,
    totalDays,
    dailyAverage: totalDays ? Math.round(totalQuantity / totalDays) : 0,
    pieceSeconds: totalQuantity ? Math.round(totalMinutes * 60 / totalQuantity) : 0,
  }
}

function ProductionTotals({ totals, latestProductCode }: { totals: ReturnType<typeof calculateProductionTotals>; latestProductCode?: string }) {
  const latest = latestProductCode !== undefined
  const productCodeParts = latestProductCode?.match(/^([^<]+)(<[^>]+>.*)$/)
  return <div className={latest ? 'production-totals production-totals-latest' : 'production-totals'}>
    {!latest && <div><span>總天數</span><strong>{formatNumber(totals.totalDays)}</strong></div>}
    <div><span>總時間</span><strong>{formatNumber(totals.totalMinutes)} <small>分</small></strong></div>
    {!latest && <div><span>1天平均</span><strong>{formatNumber(totals.dailyAverage)} <small>顆</small></strong></div>}
    <div><span>1顆平均</span><strong>{formatNumber(totals.pieceSeconds)} <small>秒</small></strong></div>
    <div className={latest ? undefined : 'production-total-quantity'}>
      {latest && <span className="production-latest-product-code">
        {productCodeParts ? <>{productCodeParts[1]}<br />{productCodeParts[2]}</> : latestProductCode}
      </span>}
      <span>總數量</span>
      <strong>{formatNumber(totals.totalQuantity)}</strong>
    </div>
  </div>
}

function ProductionMachineTotals({ records }: { records: ProductionRecord[] }) {
  const recordsByMachine = new Map<string, ProductionRecord[]>()
  for (const record of records) {
    const machine = record.machine.trim().toUpperCase()
    const machineRecords = recordsByMachine.get(machine) ?? []
    machineRecords.push(record)
    recordsByMachine.set(machine, machineRecords)
  }
  const machines = [...recordsByMachine]
    .sort(([a], [b]) => a.localeCompare(b, 'zh-Hant', { numeric: true }))
    .map(([machine, machineRecords]) => ({ machine, totals: calculateProductionTotals(machineRecords) }))
  const metrics = [
    ['totalDays', '總天數'],
    ['totalMinutes', '總時間（分）'],
    ['dailyAverage', '1天平均（顆）'],
    ['pieceSeconds', '1顆平均（秒）'],
    ['totalQuantity', '總數量'],
  ] as const

  return <section aria-label="各機台統計">
    <h3 className="production-machine-totals-title">各機台統計</h3>
    <div className="production-machine-totals-scroll" role="region" aria-label="各機台統計表格" tabIndex={0}>
      <table className="production-machine-totals" aria-label="各機台統計">
        <thead><tr>
          <th scope="col">機台</th>
          {metrics.map(([key, label]) => <th key={key} scope="col">{label}</th>)}
        </tr></thead>
        <tbody>{machines.map(({ machine, totals }) => <tr key={machine}>
          <th scope="row">{machine || '未填機台'}</th>
          {metrics.map(([key]) => <td key={key}>{formatNumber(totals[key])}</td>)}
        </tr>)}</tbody>
      </table>
    </div>
    <div className="production-machine-totals-cards">
      {machines.map(({ machine, totals }) => <article key={machine} className="production-machine-totals-card">
        <h4>{machine || '未填機台'}</h4>
        <dl>{metrics.map(([key, label]) => <div key={key}>
          <dt>{label}</dt>
          <dd>{formatNumber(totals[key])}</dd>
        </div>)}</dl>
      </article>)}
    </div>
  </section>
}

function ProductionQueryPage({ records, productCodes, lockedCodes, orders, machines, loading, readOnly, standaloneEditor, onUpdateRecord, onDeleteRecord }: { records: ProductionRecord[]; productCodes: string[]; lockedCodes: ReadonlySet<string>; orders: ProductionOption[]; machines: string[]; loading: boolean; readOnly: boolean; standaloneEditor: boolean; onUpdateRecord: EditProductionRecord; onDeleteRecord: (record: ProductionRecord) => Promise<boolean> }) {
  const [productCode, setProductCode] = useState('')
  const [stage, setStage] = useState<ProductionStage | ''>('')
  const [from, setFrom] = useState(`${today().slice(0, 8)}01`)
  const [to, setTo] = useState(today())
  const [mode, setMode] = useState<ProductionQueryMode | null>(null)
  const [editingRecord, setEditingRecord] = useState<ProductionRecord | null>(null)
  const [queryError, setQueryError] = useState('')
  const [deletingRecordId, setDeletingRecordId] = useState('')
  const selectedCode = productionOrderKey(productCode)
  const selectedCodeLocked = lockedCodes.has(selectedCode)
  const selectableProductCodes = useMemo(() => productCodes.filter((code) => !lockedCodes.has(productionOrderKey(code))), [productCodes, lockedCodes])
  const productRecords = useMemo(() => selectedCode
    ? records.filter((record) => productionOrderKey(record.product_code) === selectedCode)
    : records, [records, selectedCode])
  const availableStages = useMemo(() => selectedCode ? getRecordedProductionStages(productRecords) : [], [productRecords, selectedCode])
  const showStage = !loading && !selectedCodeLocked && availableStages.length > 0
  const selectedStage = showStage && stage && availableStages.includes(stage) ? stage : ''
  useEffect(() => {
    if (!selectedCodeLocked) return
    setProductCode('')
    setStage('')
    setMode(null)
    setQueryError('')
  }, [selectedCodeLocked])
  const resultGroups = useMemo(() => {
    if (!mode || selectedCodeLocked) return []
    const matchingRecords = productRecords.filter((record) => !selectedStage || productionStageOf(record.process_stage) === selectedStage)
    // 「查詢最後一筆」取符合產品與加工類型篩選的最新加工日，再分組顯示當天明細。
    const datedRecords = mode === 'latest' ? latestProductionDayRecords(matchingRecords)
      : matchingRecords.filter((record) => mode !== 'range' || ((!from || record.work_date >= from) && (!to || record.work_date <= to)))
    return groupProductionRecords(datedRecords.sort((a, b) =>
      `${b.work_date}-${b.created_at}-${b.id}`.localeCompare(`${a.work_date}-${a.created_at}-${a.id}`)))
  }, [mode, productRecords, selectedCodeLocked, selectedStage, from, to])
  const runQuery = (nextMode: ProductionQueryMode) => {
    setQueryError('')
    if (!selectedCode && nextMode !== 'latest') { setMode(null); setQueryError('請先輸入或選擇產品編號'); return }
    if (nextMode === 'range' && from && to && from > to) { setMode(null); setQueryError('開始日期不能晚於結束日期'); return }
    setMode(nextMode)
  }

  const deleteOneRecord = async (record: ProductionRecord) => {
    setDeletingRecordId(record.id); setQueryError('')
    await onDeleteRecord(record)
    setDeletingRecordId('')
  }

  return <>
  <section className="page-content production-system-page production-query-page" hidden={standaloneEditor && !readOnly && Boolean(editingRecord)}>
    <PageTitle eyebrow="PRODUCTION LOOKUP" title="加工數量查詢" />
    <div className="production-card query-card">
      <div className="query-fields">
        <div className="production-field-row"><label>開始日期</label><input type="date" value={from} onChange={(e) => setFrom(e.target.value)} /></div>
        <div className="production-field-row"><label>結束日期</label><input type="date" value={to} onChange={(e) => setTo(e.target.value)} /></div>
        <div className="production-field-row"><label>產品編號</label><select value={selectedCodeLocked ? '' : productCode} onChange={(e) => { setProductCode(e.target.value); setStage(''); setMode(null); setQueryError('') }}><option value="">請選擇產品編號</option><ProductionOrderSelectOptions productCodes={selectableProductCodes} orders={orders} /></select></div>
      {showStage && <div className="production-field-row"><label htmlFor="production-query-stage">加工類型</label><select id="production-query-stage" value={selectedStage} onChange={(event) => setStage(event.target.value as ProductionStage | '')}><option value="">全部類型</option><ProductionStageOptions stages={availableStages} /></select></div>}
      </div>
      <div className="query-actions">
        <button className="query-button latest" onClick={() => runQuery('latest')}><Clock3 />查詢最後一筆</button>
        <button className="query-button all" onClick={() => runQuery('all')}><Search />查詢全部</button>
        <button className="query-button range" onClick={() => runQuery('range')}><CalendarDays />日期查詢</button>
      </div>
      {queryError && <div className="form-error production-error">{queryError}</div>}
    </div>

    {loading ? <PageSkeleton /> : mode && resultGroups.map(({ code, stage: resultStage, results }) => {
      const dates = new Map(Array.from(new Set(results.map((record) => record.work_date)), (date, index) => [date, {
        label: formatDate(date), weekday: formatWeekday(date), alternate: index % 2 === 1,
      }]))
      return <div key={productionStageKey(code, resultStage)} className="production-results">
        <div className="result-title"><span>產品編號</span><strong>{code}・{PRODUCTION_STAGES[resultStage]}</strong><small>{mode === 'range' ? `${formatDate(from)} ～ ${formatDate(to)}` : mode === 'latest' ? `最後日期 ${formatDate(results[0]?.work_date || '')}・全部機台` : '全部紀錄'}</small></div>
        <div className="production-table-wrap">
          <table className={`production-table ${readOnly ? 'guest-read-only-table' : ''}`}>
            <thead><tr><th>日期</th><th>機台</th><th>時</th><th>分</th><th>數量</th><th>總時間</th><th className="production-overtime-column">加班</th><th className="production-notes-column">備註</th>{!readOnly && <th className="record-action-column" aria-label="操作" />}</tr></thead>
            <tbody>{results.map((record) => {
              const date = dates.get(record.work_date)
              return <tr key={record.id} data-date-band={date?.alternate || undefined}>
                <td><time className="production-query-date" dateTime={record.work_date.replaceAll('.', '-')}>{date?.label}{date?.weekday && <><span className="production-query-date-separator">·</span>{date.weekday}</>}</time></td>
                <td>{record.machine}</td><td>{record.hours}</td><td>{record.minutes}</td><td>{formatNumber(record.quantity)}</td><td>{formatNumber(record.total_minutes)}</td>
                <td className="production-overtime-column">{PRODUCTION_OVERTIME[record.overtime ?? 'none']}</td><td className="production-notes-column">{record.notes || '—'}</td>
                {!readOnly && <td className="record-action-column"><div className="production-row-actions">
                  <button className="production-row-edit" onClick={() => setEditingRecord(record)} disabled={Boolean(deletingRecordId)} aria-label={`編輯 ${date?.label} ${record.machine} 加工紀錄`}><Pencil />編輯</button>
                  <button className="production-row-delete" onClick={() => void deleteOneRecord(record)} disabled={Boolean(deletingRecordId)} aria-label={`刪除 ${date?.label} ${record.machine} 加工紀錄`}><Trash2 />{deletingRecordId === record.id ? '刪除中' : '刪除'}</button>
                </div></td>}
              </tr>
            })}</tbody>
          </table>
        </div>
        <ProductionTotals totals={calculateProductionTotals(results)} latestProductCode={mode === 'latest' ? code : undefined} />
        {mode === 'all' && <ProductionMachineTotals records={results} />}
      </div>
    })}
    {!loading && mode && resultGroups.length === 0 && <div className="production-results">
      <div className="production-empty"><ClipboardList />沒有符合條件的加工紀錄</div>
    </div>}
  </section>
    {(readOnly || !editingRecord) && <TableScrollControls />}
    {!readOnly && editingRecord && <ProductionRecordEditor record={editingRecord} productCodes={productCodes} orders={orders} machines={machines} standalone={standaloneEditor} close={() => setEditingRecord(null)} save={async (input, completed, reopenCompletedOn) => { await onUpdateRecord(editingRecord, input, completed, reopenCompletedOn); setEditingRecord(null) }} />}
  </>
}

const emptyToolPosition = { tool_number: '', insert_spec: '', holder_spec: '', life: '', editing: false }

type ConfirmToolChangeDelete = (title: string, description: string, execute: () => Promise<void>) => Promise<boolean>

function usedToolChangeProducts(data: ToolChangeData) {
  return new Set([...data.positions, ...data.records].map((item) => item.product_code))
}

function activeToolChangeProducts(data: ToolChangeData) {
  const deleted = new Set(data.deleted_product_codes)
  return [...new Set([...(data.product_codes ?? []), ...usedToolChangeProducts(data)])].filter((code) => !deleted.has(code)).sort()
}

function toolSpecOptions(products: Product[], category: '刀片' | '刀柄'): EditableComboOption[] {
  return products.filter((product) => product.category === category).flatMap((product) => {
    const value = product.name?.trim() || composeProductName(category, product.specification, product.size, product.chipbreaker, product.material)
    if (!value) return []
    return [{ id: product.id, value,
      label: `${product.code}｜${[value, product.brand, product.supplier].filter(Boolean).join(' · ')}`,
      searchFields: [product.code, value, product.specification, product.size, product.chipbreaker, product.material, product.brand, product.supplier].join(' ').toLowerCase(),
    }]
  })
}

type ToolChangeDraft = {
  tool: string; pieces: string; date: string; time: string; notes: string
  action: ToolChangeInput['change_action'] | ''
  reason: ToolChangeInput['reason'] | ''
}

function newToolChangeDraft(tool = ''): ToolChangeDraft {
  return { tool, date: '', time: '', pieces: '', action: '', reason: '', notes: '' }
}

function toolChangeInput({ tool, pieces, date, time, action, reason, notes }: ToolChangeDraft): ToolChangeInput {
  if (!action || !reason || !pieces.trim()) throw new Error('請填寫壽命顆數、處置方式及原因')
  return { tool_number: tool, changed_on: formatToolChangeDate(date, todayInTaipei().slice(0, 4)), changed_time: formatToolChangeTime(time), piece_count: Number(pieces), change_action: action, reason, notes }
}

function handleToolChangeEnter(event: ReactKeyboardEvent<HTMLFormElement>, addNext?: () => void) {
  if (event.key !== 'Enter' || event.nativeEvent.isComposing || event.defaultPrevented) return
  if (event.repeat) { event.preventDefault(); return }
  const { target, currentTarget } = event
  if (!(target instanceof HTMLElement) || (target instanceof HTMLTextAreaElement && event.shiftKey)) return
  // 跳過日期框右側的原生日曆按鈕，並把同組單選選項當作一欄。
  const fields = [...currentTarget.querySelectorAll<HTMLElement>(
    'select:enabled, input:enabled:not([type="radio"], [type="date"]), fieldset.tool-change-reasons:enabled, textarea:enabled:not(.tool-batch-quick-input), button[type="submit"]:enabled',
  )]
  const current = target.closest<HTMLFieldSetElement>('fieldset.tool-change-reasons') ?? target
  const index = fields.indexOf(current)
  if (index < 0 || current instanceof HTMLButtonElement) return
  event.preventDefault()
  const next = fields[index + 1]
  if (addNext && (!next || next instanceof HTMLButtonElement)) {
    addNext()
  } else if (next instanceof HTMLFieldSetElement) {
    (next.querySelector<HTMLInputElement>('input:checked') ?? next.querySelector<HTMLInputElement>('input'))?.focus()
  } else {
    next?.focus()
  }
}

function ToolChangeDateField({ date, change, disabled }: { date: string; change: (date: string) => void; disabled: boolean }) {
  const dateInputId = useId()
  const todayDate = todayInTaipei()
  const normalizedDate = formatToolChangeDate(date, todayDate.slice(0, 4))
  return <div className="field">
    <span><label htmlFor={dateInputId}>日期</label></span>
    <div className="tool-change-date-control">
      <input id={dateInputId} required disabled={disabled} type="text" inputMode="numeric" enterKeyHint="next" placeholder="10/20 或 1020" value={date}
        onChange={(event) => change(event.target.value)}
        onBlur={(event) => change(formatToolChangeDate(event.target.value, todayDate.slice(0, 4)))} />
      <span className="tool-change-date-picker">
        <CalendarDays aria-hidden="true" />
        <input type="date" aria-label="開啟日期選擇器" disabled={disabled} max={todayDate} value={/^\d{4}-\d{2}-\d{2}$/.test(normalizedDate) ? normalizedDate : ''}
          onChange={(event) => change(event.target.value)} />
      </span>
    </div>
  </div>
}

function ToolChangeFields({ draft, change, positions, position, disabled, editing = false, toolSelectRef }: {
  draft: ToolChangeDraft; change: (draft: ToolChangeDraft) => void; positions: ToolPosition[]
  position?: ToolPosition; disabled: boolean; editing?: boolean; toolSelectRef?: RefObject<HTMLSelectElement>
}) {
  const { tool, pieces, date, time, action, reason, notes } = draft
  const choiceId = useId()
  return <>
    <div className="tool-change-fields">
      <Field label="刀號"><select ref={toolSelectRef} required disabled={disabled || !positions.length} value={tool} onChange={(event) => change({ ...draft, tool: event.target.value })}><option value="">請選擇刀號</option>{positions.map((item) => <option key={item.tool_number}>{item.tool_number}</option>)}</select></Field>
      {editing && position && <p className="tool-change-specs">
        <span>刀片  <strong>{position.insert_spec}</strong></span><span>刀柄  <strong>{position.holder_spec}</strong></span>
      </p>}
      <div className="tool-change-measurements">
        <ToolChangeDateField date={date} disabled={disabled} change={(value) => change({ ...draft, date: value })} />
        <Field label="時間"><input required disabled={disabled} type="text" inputMode="numeric" enterKeyHint="next" placeholder="24小時制" value={time}
          onChange={(event) => change({ ...draft, time: event.target.value })}
          onBlur={(event) => change({ ...draft, time: formatToolChangeTime(event.target.value) })} /></Field>
        <Field label="壽命"><input required disabled={disabled} type="number" inputMode="numeric" enterKeyHint="next" min="0" max="2147483647" step="1" value={pieces} onChange={(event) => change({ ...draft, pieces: event.target.value })} /></Field>
      </div>
    </div>
    <div className="tool-change-choice">
      <span id={`${choiceId}-reason`}>原因</span>
      <fieldset className="tool-change-reasons" aria-labelledby={`${choiceId}-reason`} disabled={disabled}>
        {Object.entries(TOOL_CHANGE_REASONS).map(([value, label]) => {
          const select = () => {
            if (reason !== value) change({ ...draft, reason: value as ToolChangeInput['reason'] })
          }
          return <label key={value}><input type="radio" required name="tool-change-reason" checked={reason === value} onFocus={select} onChange={select} />{value} {label}</label>
        })}
      </fieldset>
    </div>
    <div className="tool-change-choice">
      <span id={`${choiceId}-action`}>處置方式</span>
      <fieldset className="tool-change-reasons" aria-labelledby={`${choiceId}-action`} disabled={disabled}>
        {Object.entries(TOOL_CHANGE_ACTIONS).map(([value, label]) => {
          const select = () => {
            if (action !== value) change({ ...draft, action: value as ToolChangeInput['change_action'] })
          }
          return <label key={value}><input type="radio" required name="tool-change-action" checked={action === value} onFocus={select} onChange={select} />{label}</label>
        })}
      </fieldset>
    </div>
    {(reason === 'D' || editing) && <Field label={reason === 'D' ? '其他原因說明' : '說明'}><textarea required={reason === 'D'} disabled={disabled} value={notes} onChange={(event) => change({ ...draft, notes: event.target.value })} /></Field>}
  </>
}

function ToolChangeEditModal({ record, positions, close, save }: {
  record: ToolChangeRecord; positions: ToolPosition[]; close: () => void; save: (input: ToolChangeInput) => Promise<void>
}) {
  const [draft, setDraft] = useState<ToolChangeDraft>({
    tool: record.tool_number, pieces: String(record.piece_count), date: record.changed_on, time: record.changed_time.slice(0, 5),
    action: record.change_action, reason: record.reason, notes: record.notes,
  })
  const [saving, setSaving] = useState(false)
  const [error, setError] = useState('')
  const available = positions.some((item) => item.tool_number === record.tool_number) ? positions : [record, ...positions]
  const position = draft.tool === record.tool_number ? record : available.find((item) => item.tool_number === draft.tool)
  const dismiss = () => { if (!saving) close() }
  const submit = async (event: FormEvent) => {
    event.preventDefault()
    if (saving || !position) return
    setSaving(true); setError('')
    try { await save(toolChangeInput(draft)) }
    catch (failure) { setError(messageFor(failure)) }
    finally { setSaving(false) }
  }
  return <Modal title="編輯換刀紀錄" size="tool-change-edit-modal" close={dismiss}>
    <form onSubmit={(event) => void submit(event)} onKeyDown={handleToolChangeEnter}>
      <p className="option-help">{record.product_code} · {record.machine}</p>
      <ToolChangeFields draft={draft} change={setDraft} positions={available} position={position} disabled={saving} editing />
      {error && <p role="alert" className="form-error">{error}</p>}
      <div className="tool-change-actions"><button type="button" className="button tool-change-action" disabled={saving} onClick={dismiss}>取消</button><button type="submit" className="button primary" disabled={saving}><Save />{saving ? '儲存中' : '儲存修改'}</button></div>
    </form>
  </Modal>
}

type ToolChangeEntryRow = { key: number; draft: ToolChangeDraft; suggestedTool?: string }

function hasToolChangeDraft({ draft, suggestedTool = '' }: ToolChangeEntryRow) {
  const { tool, ...fields } = draft
  return tool !== suggestedTool || Object.values(fields).some((value) => value.trim())
}

function isBlankClick(target: EventTarget | null) {
  return target instanceof Element && !target.closest('button, a, label, input, select, textarea, [role="button"], [contenteditable="true"]')
}

function ToolChangeEntry({ positions, disabled, suggestedTool, onSaving, onSaved }: {
  positions: ToolPosition[]; disabled: boolean; suggestedTool: { tool: string } | null
  onSaving: (saving: boolean) => void; onSaved: (records: ToolChangeRecord[]) => void
}) {
  const [rows, setRows] = useState<ToolChangeEntryRow[]>(() => [{ key: 1, draft: newToolChangeDraft() }])
  const [selectedKey, setSelectedKey] = useState<number | null>(null)
  const [quickText, setQuickText] = useState('')
  const [quickFeedback, setQuickFeedback] = useState<{ text: string; invalid: boolean } | null>(null)
  const [rowErrors, setRowErrors] = useState<Record<number, string>>({})
  const [saving, setSaving] = useState(false)
  const [savedCount, setSavedCount] = useState(0)
  const [message, setMessage] = useState('')
  const nextRow = useRef(2)
  const editorId = useId()
  const editorTool = useRef<HTMLSelectElement>(null)
  const quickInput = useRef<HTMLTextAreaElement>(null)
  const pending = useRef(new Map<number, { payload: string; id: string }>())
  const validationErrors = new Map<number, string>()
  const readyRows = rows.flatMap(({ key, draft }) => {
    if (!draft.tool || !draft.date.trim() || !draft.time.trim() || !draft.pieces.trim() || !draft.reason || !draft.action) return []
    try {
      const position = positions.find((item) => item.tool_number === draft.tool)
      if (!position) throw new Error('請選擇刀號')
      const input = cleanToolChange(toolChangeInput({ ...draft, notes: draft.reason === 'D' ? draft.notes : '' }))
      return [{ key, draft, position, input }]
    } catch (failure) {
      validationErrors.set(key, messageFor(failure))
      return []
    }
  })
  const readyKeys = new Set(readyRows.map(({ key }) => key))
  const hasQuickText = Boolean(quickText.trim())
  const locked = saving || disabled
  const selected = rows.find((row) => row.key === selectedKey)
  const selectedPosition = positions.find((position) => position.tool_number === selected?.draft.tool)
  const selectedIsReady = selectedKey !== null && readyKeys.has(selectedKey)
  const selectedError = selected && (validationErrors.get(selected.key) || rowErrors[selected.key])

  const fitQuickInput = useCallback(() => {
    const input = quickInput.current
    if (!input) return
    // 先還原初始高度，刪除或清空文字時也能縮回；再依內容高度加上邊框。
    input.style.height = 'auto'
    input.style.height = `${input.scrollHeight + input.offsetHeight - input.clientHeight}px`
  }, [])

  useLayoutEffect(fitQuickInput, [fitQuickInput, quickText])

  useEffect(() => {
    const input = quickInput.current
    if (!input) return
    let previousWidth = input.getBoundingClientRect().width
    const observer = new ResizeObserver(([entry]) => {
      const width = entry.target.getBoundingClientRect().width
      if (width === previousWidth) return
      previousWidth = width
      fitQuickInput()
    })
    observer.observe(input)
    return () => observer.disconnect()
  }, [fitQuickInput])

  useEffect(() => {
    if (!suggestedTool) return
    setRows((current) => {
      const blank = current.find((row) => !hasToolChangeDraft(row))
      if (!blank) return current
      return current.map((row) => row === blank ? { ...row, draft: newToolChangeDraft(suggestedTool.tool), suggestedTool: suggestedTool.tool } : row)
    })
  }, [suggestedTool])

  const selectRow = (key: number) => {
    setSelectedKey(key)
    requestAnimationFrame(() => editorTool.current?.focus())
  }

  const addRow = () => {
    const draftRow = rows.find((row) => !readyKeys.has(row.key) && hasToolChangeDraft(row))
      ?? rows.find((row) => !hasToolChangeDraft(row))
    const key = draftRow?.key ?? nextRow.current++
    if (!draftRow) setRows((current) => [...current, { key, draft: newToolChangeDraft() }])
    selectRow(key)
  }

  const removeRow = (key: number) => {
    pending.current.delete(key)
    const index = rows.findIndex((row) => row.key === key)
    const remaining = rows.filter((row) => row.key !== key)
    const next = remaining[index] ?? remaining.at(-1)
    if (next) {
      setRows(remaining)
      selectRow(next.key)
    } else {
      const newKey = nextRow.current++
      setRows([{ key: newKey, draft: newToolChangeDraft() }])
      setSelectedKey(null)
    }
  }

  const importQuickRows = () => {
    const problems: string[] = []
    const tools = new Set(positions.map(({ tool_number }) => tool_number))
    const today = todayInTaipei()
    const drafts = quickText.split(/\r\n?|\n/).flatMap((line, index) => {
      if (!line.trim()) return []
      try {
        const draft = parseToolChangeQuickLine(line, today.slice(0, 4))
        if (!tools.has(draft.tool)) throw new Error(`這張換刀卡沒有刀號 ${draft.tool}`)
        if (draft.date > today) throw new Error('日期不得晚於今天')
        cleanToolChange(toolChangeInput(draft))
        return [draft]
      } catch (failure) {
        problems.push(`第 ${index + 1} 行：${messageFor(failure)}`)
        return []
      }
    })
    if (problems.length) {
      setQuickFeedback({ text: problems.join('\n'), invalid: true })
      return
    }
    if (!drafts.length) return

    const blank = rows.find((row) => !hasToolChangeDraft(row))
    const imported = drafts.map((draft, index) => ({
      key: index === 0 && blank ? blank.key : nextRow.current++, draft,
    }))
    setRows([...rows.filter(hasToolChangeDraft), ...imported])
    if (!selected || selectedIsReady || !hasToolChangeDraft(selected)) setSelectedKey(null)
    setQuickText('')
    setQuickFeedback({ text: `已帶入 ${formatNumber(drafts.length)} 筆，請核對後儲存。`, invalid: false })
  }

  const updateRow = (key: number, draft: ToolChangeDraft) => {
    setRows((current) => current.map((row) => row.key === key ? { ...row, draft } : row))
    setRowErrors((current) => ({ ...current, [key]: '' }))
  }

  const submit = async (event: FormEvent) => {
    event.preventDefault()
    if (locked || hasQuickText || !readyRows.length) return
    setRowErrors({})

    setSaving(true); onSaving(true); setMessage('')
    const saved: ToolChangeRecord[] = []
    const savedKeys = new Set<number>()
    let failedKey: number | undefined
    // 沿用單筆登記的請求編號，重試時能取回已寫入但當時未收到回應的紀錄。
    for (const { key, position, input } of readyRows) {
      try {
        const payload = JSON.stringify([position, input])
        const prior = pending.current.get(key)
        const request = prior?.payload === payload ? prior : { payload, id: crypto.randomUUID() }
        pending.current.set(key, request)
        saved.push(await saveToolChange(request.id, position, input))
        pending.current.delete(key)
        savedKeys.add(key)
      } catch (failure) {
        failedKey = key
        setRowErrors({ [key]: `儲存失敗：${messageFor(failure)}` })
        break
      }
    }
    const total = savedCount + saved.length
    setSaving(false); onSaving(false)
    onSaved(saved)
    if (failedKey !== undefined) {
      setSavedCount(total)
      setRows((current) => current.filter(({ key }) => !savedKeys.has(key)))
      if (selectedIsReady) selectRow(failedKey)
    } else {
      const tool = saved.at(-1)?.tool_number ?? ''
      const drafts = rows.filter((row) => !savedKeys.has(row.key) && hasToolChangeDraft(row))
      setRows(drafts.length ? drafts : [{ key: nextRow.current++, draft: newToolChangeDraft(tool), suggestedTool: tool }])
      setSavedCount(0)
      setQuickFeedback(null)
      setMessage(total === 1 ? `${tool} 的換刀紀錄已登記` : `已登記 ${formatNumber(total)} 筆換刀紀錄`)
      if (!drafts.some((row) => row.key === selectedKey)) setSelectedKey(null)
    }
  }

  return <section className="production-card tool-change-card tool-change-entry" aria-labelledby="tool-change-entry-heading"
    onClick={(event) => { if (!locked && selected && isBlankClick(event.target)) setSelectedKey(null) }}>
    <h3 id="tool-change-entry-heading">換刀紀錄</h3>
    <form noValidate onSubmit={(event) => void submit(event)} onKeyDown={(event) => handleToolChangeEnter(event, selectedIsReady && readyRows.length > 1 ? addRow : undefined)} aria-busy={saving}>
      <div className="tool-batch-quick">
        <Field label="快速輸入">
          <textarea ref={quickInput} className="tool-batch-quick-input" rows={3} disabled={locked || !positions.length} value={quickText} spellCheck={false}
            placeholder={'ex: T1+1130+0830+1000+A+1'}
            onChange={(event) => { setQuickText(event.target.value); setQuickFeedback(null) }} />
        </Field>
        <div className="tool-batch-quick-actions">
          <p>每行一筆，以空格或 + 分隔刀號、日期、時間、壽命、原因、處置。原因用 A～D 或說明，處置 1 換一角、2 換一片。</p>
          <div className="tool-batch-quick-buttons">
            <button type="button" className="button tool-change-action" disabled={locked || !positions.length}
              aria-expanded={Boolean(selected)} aria-controls={selected ? editorId : undefined} onClick={addRow}>單筆輸入</button>
            <button type="button" className="button tool-change-action" disabled={locked || !hasQuickText || !positions.length} onClick={importQuickRows}>批次填入</button>
          </div>
        </div>
        {quickFeedback && <p className={quickFeedback.invalid ? 'form-error' : 'form-message'} role={quickFeedback.invalid ? 'alert' : 'status'}>{quickFeedback.text}</p>}
      </div>
      {selected && <fieldset id={editorId} className="tool-batch-row" disabled={locked || !positions.length} aria-label="換刀紀錄輸入欄">
        <ToolChangeFields draft={selectedPosition ? selected.draft : { ...selected.draft, tool: '' }}
          change={(draft) => updateRow(selected.key, draft)} positions={positions}
          disabled={locked || !positions.length} toolSelectRef={editorTool} />
        {hasToolChangeDraft(selected) && <button type="button" className="button tool-change-icon tool-batch-remove" aria-label={`移除第 ${selected.key} 筆`} title="移除此筆"
          onClick={() => removeRow(selected.key)}><Trash2 aria-hidden="true" /></button>}
        {selectedError && <p className="form-error" role="alert">{selectedError}</p>}
      </fieldset>}
      {readyRows.length > 0 && <ul className="tool-batch-list" aria-label="待儲存換刀紀錄">
        {readyRows.map(({ key, draft }) => <li key={key}>
          <button type="button" className="tool-batch-list-item" aria-pressed={selectedKey === key} disabled={locked} onClick={() => selectRow(key)}>
            <strong className="tool-batch-list-tool"><span>{key}.</span>{' '}<span>{draft.tool || '—'}</span></strong>
            <span>{draft.date || '—'} · {draft.time || '—'}</span>
            <span>{draft.pieces === '' ? '—' : `${formatNumber(Number(draft.pieces))} 顆`}</span>
            <span>{draft.reason ? `${draft.reason} ${TOOL_CHANGE_REASONS[draft.reason]}` : '—'}{draft.reason === 'D' && draft.notes.trim() && ` · ${draft.notes}`}</span>
            <span>{draft.action ? TOOL_CHANGE_ACTIONS[draft.action] : '—'}</span>
          </button>
          {rowErrors[key] && selectedKey !== key && <p className="form-error">{rowErrors[key]}</p>}
        </li>)}
      </ul>}
      {savedCount > 0 && <p className="form-message" role="status">已登記 {formatNumber(savedCount)} 筆，可修正後再儲存剩餘紀錄。</p>}
      {(selected || readyRows.length > 0) && <div className="tool-change-actions tool-batch-actions">
        {selected && <button type="button" className="button tool-change-action" disabled={locked || !selectedIsReady} onClick={addRow}><Plus aria-hidden="true" />下一筆</button>}
        {readyRows.length > 0 && <button type="submit" className="button tool-entry-submit" disabled={locked || hasQuickText}><Save aria-hidden="true" />{saving ? '儲存中…' : readyRows.length > 1 ? `儲存 ${formatNumber(readyRows.length)} 筆` : '儲存'}</button>}
      </div>}
    </form>
    {message && <p role="status" className="form-message">{message}</p>}
  </section>
}

const toolLifeDifference = new Intl.NumberFormat('zh-TW', { signDisplay: 'exceptZero' })
const toolLifeHours = new Intl.NumberFormat('zh-TW', { minimumFractionDigits: 1, maximumFractionDigits: 1 })
const toolLifeOrder = new Intl.Collator('zh-TW', { numeric: true })

type ToolLifeRow = ReturnType<typeof summarizeToolLife>[number] & {
  difference: number | null
  estimatedMinutes: number | null
}

function formatToolLifeEstimate(minutes: number | null) {
  return minutes == null ? '—' : `${toolLifeHours.format(minutes / 60)} 小時`
}

function ToolLifeRows({ rows }: { rows: ToolLifeRow[] }) {
  return <ul className="tool-life-groups">
    {rows.map(({ key, machine, tool, average, count, replacedInserts, defaultLife, difference, estimatedMinutes }) => {
      const progress = defaultLife != null && defaultLife > 0 ? Math.min(average / defaultLife, 1) * 100 : null
      const averageLabel = `${formatNumber(average)} 顆`
      const presetLabel = defaultLife == null ? '未設定' : `${formatNumber(defaultLife)} 顆`

      return <li key={key} className="tool-life-group">
        <p className="tool-life-group-meta">
          <strong>{machine} · {tool}</strong> · 換刀 {formatNumber(count)} 次 · 換 {formatNumber(replacedInserts)} 片
          <span className="tool-life-estimated-time">估計加工時間 {formatToolLifeEstimate(estimatedMinutes)}</span>
        </p>
        <div className="tool-life-chart" role="img" aria-label={`實際平均 ${averageLabel}，預設壽命 ${presetLabel}`}>
          <div className="tool-life-chart-label">
            <p className="tool-life-chart-average" style={progress == null ? undefined : {
              left: `${progress}%`, transform: `translateX(-${progress}%)`,
            }}>
              <strong>{averageLabel}</strong>
            </p>
          </div>
          {progress != null && <>
            <span className="tool-life-chart-zero" aria-hidden="true">0</span>
            <div className="tool-life-track" aria-hidden="true">
              <span className="tool-life-bar-average" style={{ width: `${progress}%` }} />
            </div>
          </>}
          <span className="tool-life-chart-preset">
            <strong>{presetLabel}</strong>
          </span>
        </div>
        <dl className="tool-life-comparison">
          <dt>差值</dt>
          <dd className="tool-life-difference" data-difference={difference == null ? undefined : Math.sign(difference)}>
            {difference == null ? '—' : `${toolLifeDifference.format(difference)} 顆`}
          </dd>
        </dl>
      </li>
    })}
  </ul>
}

function productionMinutesPerPieceByMachine(records: ProductionRecord[], productCode: string) {
  const order = productionOrderKey(productCode)
  const part = productionPartKey(productCode)
  // 短品號納入各訂單後綴；換刀卡指定完整訂單編號時只用該訂單的加工紀錄。
  const productKey = order === part ? productionPartKey : productionOrderKey
  const totals = new Map<string, { minutes: number; quantity: number }>()
  for (const record of records) {
    if (productKey(record.product_code) !== order || !(record.total_minutes > 0 && record.quantity > 0)) continue
    const machine = productionOrderKey(record.machine)
    const total = totals.get(machine) ?? { minutes: 0, quantity: 0 }
    total.minutes += record.total_minutes
    total.quantity += record.quantity
    totals.set(machine, total)
  }
  return new Map(Array.from(totals, ([machine, total]) => [machine, total.minutes / total.quantity]))
}

function ToolLifeAnalysis({ data, productCode, machine, productionRecords }: {
  data: ToolChangeData; productCode: string; machine: string; productionRecords: ProductionRecord[]
}) {
  const inserts = useMemo(() => {
    const minutesPerPiece = productionMinutesPerPieceByMachine(productionRecords, productCode)
    const byInsert = new Map<string, ToolLifeRow[]>()
    for (const group of summarizeToolLife(data, productCode)) {
      const minutes = minutesPerPiece.get(productionOrderKey(group.machine))
      const row = { ...group,
        difference: group.defaultLife == null ? null : group.average - group.defaultLife,
        estimatedMinutes: minutes === undefined ? null : minutes * group.average,
      }
      const matching = byInsert.get(group.insert)
      if (matching) matching.push(row)
      else byInsert.set(group.insert, [row])
    }
    return [...byInsert].sort(([a], [b]) => toolLifeOrder.compare(a, b))
      .map(([insert, rows], index) => ({
        insert,
        rows: rows.sort((a, b) => toolLifeOrder.compare(a.tool, b.tool) || toolLifeOrder.compare(a.machine, b.machine)),
        hue: (210 + index * 137.508) % 360,
      }))
  }, [data, productCode, productionRecords])
  const comparisons = (machine ? inserts.flatMap((group) => {
    const rows = group.rows.filter((row) => row.machine === machine)
    return rows.length ? [{ ...group, rows }] : []
  }) : [...inserts]).sort((a, b) => toolLifeOrder.compare(a.rows[0].tool, b.rows[0].tool)
    || toolLifeOrder.compare(a.insert, b.insert))

  return <section className="production-card tool-change-card tool-life-analysis" aria-labelledby="tool-life-analysis-heading">
    <h3 id="tool-life-analysis-heading">壽命分析</h3>
    <p className="tool-life-scope">
      {productCode} · {machine ? `${machine} · 長條值為平均值` : '同刀片規格跨機台比較 · 長條按各列預設壽命顯示'}
    </p>
    {comparisons.length === 0 ? <p className="tool-life-empty">{machine ? '這個產品在所選機台尚無換刀紀錄可分析。' : '這個產品尚無換刀紀錄可分析。'}</p>
      : <div className="tool-life-insert-list">
        {comparisons.map(({ insert, rows, hue }) => <section className="tool-life-insert-group" key={insert}
          style={{ '--tool-life-insert-hue': hue } as CSSProperties}>
          <h4>{insert}</h4>
          <ToolLifeRows rows={rows} />
        </section>)}
      </div>}
  </section>
}

function ToolPositionCopyModal({ productCode, machine, positions, sources, close, save }: {
  productCode: string; machine: string; positions: ToolPosition[]; sources: ToolPosition[]
  close: () => void; save: (source: string, overwrite: boolean) => Promise<void>
}) {
  const [source, setSource] = useState('')
  const [overwrite, setOverwrite] = useState(false)
  const [saving, setSaving] = useState(false)
  const [error, setError] = useState('')
  const sourceMachines = [...new Set(sources.map((item) => item.machine))].sort()
  const sourcePositions = sources.filter((item) => item.machine === source)
    .sort((a, b) => a.tool_number.localeCompare(b.tool_number, 'zh-TW', { numeric: true }))
  const current = new Map(positions.map((item) => [item.tool_number, item]))
  const additions: string[] = []
  const updates: string[] = []
  for (const item of sourcePositions) {
    const existing = current.get(item.tool_number)
    if (!existing) additions.push(item.tool_number)
    else if (!sameToolPositionConfig(item, existing)) updates.push(item.tool_number)
  }
  const changeCount = additions.length + (overwrite ? updates.length : 0)

  const submit = async (event: FormEvent) => {
    event.preventDefault()
    if (saving || !changeCount) return
    setSaving(true); setError('')
    try { await save(source, overwrite) }
    catch (failure) { setError(messageFor(failure)) }
    finally { setSaving(false) }
  }

  return <Modal title="套用機台配置" size="tool-position-copy-modal" close={() => { if (!saving) close() }}>
    <form onSubmit={(event) => void submit(event)}>
      <p className="tool-position-copy-target">{productCode} · 目的機台 {machine}</p>
      <Field label="來源機台">
        <select required disabled={saving} value={source} onChange={(event) => { setSource(event.target.value); setOverwrite(false); setError('') }}>
          <option value="">請選擇機台</option>
          {sourceMachines.map((code) => <option key={code}>{code}</option>)}
        </select>
      </Field>
      {Boolean(additions.length) && <p className="tool-position-copy-preview">新增刀號 {additions.join('、')}</p>}
      {Boolean(updates.length) && <label className="tool-position-copy-overwrite">
        <input type="checkbox" checked={overwrite} disabled={saving} onChange={(event) => setOverwrite(event.target.checked)} />
        <span>更新同刀號的配置<small>{updates.join('、')}</small></span>
      </label>}
      {Boolean(sourcePositions.length) && !additions.length && !updates.length && <p className="tool-position-copy-preview">來源機台的刀位配置已套用。</p>}
      {error && <p role="alert" className="form-error">{error}</p>}
      <div className="tool-change-actions">
        <button type="button" className="button tool-change-action" disabled={saving} onClick={close}>取消</button>
        <button type="submit" className="button primary" disabled={saving || !changeCount}><Copy aria-hidden="true" />{saving ? '套用中…' : '套用'}</button>
      </div>
    </form>
  </Modal>
}

function ToolChangesPage({ machines, inventoryProducts, productionRecords, confirmDelete }: {
  machines: string[]; inventoryProducts: Product[]; productionRecords: ProductionRecord[]
  confirmDelete: ConfirmToolChangeDelete
}) {
  const [data, setData] = useState<ToolChangeData | null>(null)
  const [error, setError] = useState('')
  const [message, setMessage] = useState<{ text: string; location: 'positions' | 'page' } | null>(null)
  const [busy, setBusy] = useState(false)
  const [reload, setReload] = useState(0)
  const [product, setProduct] = useState('')
  const [machine, setMachine] = useState('')
  const [suggestedTool, setSuggestedTool] = useState<{ tool: string } | null>(null)
  const [positionDraft, setPositionDraft] = useState<typeof emptyToolPosition | null>(null)
  const [selectedTool, setSelectedTool] = useState('')
  const [copyOpen, setCopyOpen] = useState(false)
  const [editingRecord, setEditingRecord] = useState<ToolChangeRecord | null>(null)
  const [historyTool, setHistoryTool] = useState('')
  const [historyFrom, setHistoryFrom] = useState('')
  const [historyTo, setHistoryTo] = useState('')
  const insertOptions = useMemo(() => toolSpecOptions(inventoryProducts, '刀片'), [inventoryProducts])
  const holderOptions = useMemo(() => toolSpecOptions(inventoryProducts, '刀柄'), [inventoryProducts])
  const products = data ? activeToolChangeProducts(data) : []
  const productCode = products.includes(product) ? product : ''
  const hasContext = Boolean(productCode && machine)
  const canConfigureMachine = machines.some((code) => toolChangeCode(code) === machine)
  const matchesCard = (row: ToolPosition) => row.product_code === productCode && row.machine === machine
  const positions = (data?.positions ?? []).filter(matchesCard).sort((a, b) => a.tool_number.localeCompare(b.tool_number, 'zh-TW', { numeric: true }))
  const copySources = (data?.positions ?? []).filter((item) => item.product_code === productCode && item.machine !== machine)
  const positionActionsDisabled = busy || copyOpen || Boolean(positionDraft)
  const selectedPosition = positions.find((item) => item.tool_number === selectedTool)
  const availableMachines = [...new Set([...machines.map(toolChangeCode), ...(data?.positions ?? []).map((row) => row.machine), ...(data?.records ?? []).map((row) => row.machine)])].sort()
  const cardRecords = (data?.records ?? []).filter(matchesCard)
  const historyTools = [...new Set(cardRecords.map((record) => record.tool_number))].sort((a, b) => a.localeCompare(b, 'zh-TW', { numeric: true }))
  const history = cardRecords.filter((record) => (!historyTool || record.tool_number === historyTool)
    && (!historyFrom || record.changed_on >= historyFrom) && (!historyTo || record.changed_on <= historyTo))
    .sort(compareToolChangeHistory)

  useEffect(() => {
    let current = true
    void loadToolChanges().then((result) => { if (current) setData(result) }, (failure) => { if (current) setError(messageFor(failure)) })
    return () => { current = false }
  }, [reload])

  useEffect(() => {
    if (!selectedTool || positionActionsDisabled || editingRecord) return
    const deselect = (event: MouseEvent) => {
      const { target } = event
      if (target instanceof Element && !target.closest('.modal-backdrop') && isBlankClick(target)) setSelectedTool('')
    }
    document.addEventListener('click', deselect)
    return () => document.removeEventListener('click', deselect)
  }, [selectedTool, positionActionsDisabled, editingRecord])

  const resetCardSelection = () => {
    setSuggestedTool(null); setHistoryTool(''); setPositionDraft(null); setSelectedTool(''); setEditingRecord(null); setCopyOpen(false); setError(''); setMessage(null)
  }

  const savePosition = async (event: FormEvent) => {
    event.preventDefault()
    if (!data || !hasContext || !canConfigureMachine || !positionDraft || busy) return
    if (!positionDraft.editing && positions.some((item) => item.tool_number === toolChangeCode(positionDraft.tool_number))) {
      setError('這個刀號已設定，請在清單選取刀號，再按編輯圖示')
      return
    }
    setBusy(true); setError(''); setMessage(null)
    try {
      const saved = await saveToolPosition({ ...positionDraft, product_code: productCode, machine,
        default_life: positionDraft.life === '' ? null : Number(positionDraft.life),
      }, positionDraft.editing)
      setData((current) => current && { ...current, positions: [...current.positions.filter((item) => !matchesCard(item) || item.tool_number !== saved.tool_number), saved] })
      setSuggestedTool({ tool: saved.tool_number })
      setSelectedTool(saved.tool_number)
      setPositionDraft(null)
      setMessage({ text: `${saved.tool_number} 的刀位規格已儲存`, location: 'positions' })
    } catch (failure) { setError(messageFor(failure)) }
    finally { setBusy(false) }
  }

  const removePosition = async () => {
    if (!selectedPosition || positionActionsDisabled) return
    const { product_code, machine, tool_number } = selectedPosition
    setBusy(true); setError(''); setMessage(null)
    try {
      const deleted = await confirmDelete('刪除刀位', `${product_code}・${machine}・${tool_number} 的配置會移除，既有換刀紀錄仍可查詢。`, () => deleteToolPosition(selectedPosition))
      if (!deleted) return
      setData((current) => current && { ...current, positions: current.positions.filter((item) => !matchesCard(item) || item.tool_number !== tool_number) })
      setSelectedTool('')
      setMessage({ text: `${tool_number} 的刀位已刪除`, location: 'positions' })
    } finally { setBusy(false) }
  }

  const removeHistory = async (record: ToolChangeRecord) => {
    if (busy) return
    setBusy(true); setError(''); setMessage(null)
    try {
      const deleted = await confirmDelete('刪除換刀紀錄', `${record.product_code}・${record.machine}・${record.tool_number}・${formatDate(record.changed_on)} ${record.changed_time.slice(0, 5)}，刪除後無法復原。`, () => deleteToolChange(record.id))
      if (!deleted) return
      setData((current) => current && { ...current, records: current.records.filter((item) => item.id !== record.id) })
      if (historyTool === record.tool_number && !cardRecords.some((item) => item.id !== record.id && item.tool_number === historyTool)) setHistoryTool('')
      setMessage({ text: '換刀紀錄已刪除', location: 'page' })
    } finally { setBusy(false) }
  }

  const exportHistory = async () => {
    setBusy(true); setError(''); setMessage(null)
    try {
      const { downloadToolChangeWorkbook } = await import('./lib/adminDataWorkbook')
      await downloadToolChangeWorkbook(history, productCode, machine)
    } catch (failure) { setError(messageFor(failure)) }
    finally { setBusy(false) }
  }

  return <section className="page-content production-system-page tool-changes-page">
    <PageTitle eyebrow="TOOL CHANGE LOG" title="換刀紀錄" />
    {error && <p role="alert" className="form-error">{error}</p>}
    {message?.location === 'page' && <p role="status" className="form-message">{message.text}</p>}
    {!busy && error && <button type="button" className="button tool-change-action" onClick={() => { setError(''); setMessage(null); setData(null); setReload((current) => current + 1) }}><RefreshCw />重新載入</button>}
    {!data ? !error && <PageSkeleton /> : <>
      <section className="production-card tool-change-card" aria-label="換刀卡範圍">
        <div className="tool-change-fields">
          <Field label="產品編號"><select value={productCode} disabled={busy || copyOpen || !products.length} onChange={(event) => { setProduct(event.target.value); resetCardSelection() }}><option value="">請選擇產品編號</option>{products.map((code) => <option key={code}>{code}</option>)}</select></Field>
          <Field label="機台"><select value={machine} disabled={busy || copyOpen} onChange={(event) => { setMachine(event.target.value); resetCardSelection() }}><option value="">請選擇機台</option>{availableMachines.map((code) => <option key={code}>{code}</option>)}</select></Field>
        </div>
        {!hasContext && <p className="option-help">{products.length ? '選擇產品編號及機台，即可開啟該張換刀卡。' : '請先到「基礎資料設定 → 換刀產品編號」新增產品編號。'}</p>}
      </section>
      {hasContext && <>
        <section className="production-card tool-change-card tool-change-positions" aria-labelledby="tool-positions-heading">
          <div className="tool-change-card-head">
            <div className="tool-position-heading">
              <h3 id="tool-positions-heading">刀具配置</h3>
              {message?.location === 'positions' && <p role="status" className="form-message tool-position-message">{message.text}</p>}
            </div>
            <div className="tool-position-actions">
              <button type="button" className="button tool-change-icon tool-position-add" aria-label="新增刀位" title="新增刀位"
                disabled={positionActionsDisabled || !canConfigureMachine} onClick={() => setPositionDraft(emptyToolPosition)}><Plus aria-hidden="true" /></button>
              <button type="button" className="button tool-change-icon tool-position-edit" aria-label="編輯選取的刀位" title="編輯刀位"
                disabled={positionActionsDisabled || !canConfigureMachine || !selectedPosition}
                onClick={() => selectedPosition && setPositionDraft({ ...selectedPosition, life: selectedPosition.default_life?.toString() ?? '', editing: true })}><Pencil aria-hidden="true" /></button>
              <button type="button" className="button tool-change-icon tool-position-delete" aria-label="刪除選取的刀位" title="刪除刀位"
                disabled={positionActionsDisabled || !selectedPosition}
                onClick={() => void removePosition()}><Trash2 aria-hidden="true" /></button>
              <button type="button" className="button tool-change-icon tool-position-copy" aria-label="套用機台配置" title="套用機台配置"
                disabled={positionActionsDisabled || !canConfigureMachine || !copySources.length}
                onClick={() => { setError(''); setMessage(null); setCopyOpen(true) }}><Copy aria-hidden="true" /></button>
            </div>
          </div>
          {positionDraft ? <form onSubmit={(event) => void savePosition(event)} onKeyDown={preventInputEnterSubmit}>
            <div className="tool-change-fields tool-position-columns">
              <div className="tool-position-basic-fields">
                <Field label="刀號"><input required disabled={busy} readOnly={positionDraft.editing} value={positionDraft.tool_number} onChange={(event) => setPositionDraft({ ...positionDraft, tool_number: event.target.value })} placeholder="T1" /></Field>
                <Field label="預設壽命"><input type="number" inputMode="numeric" min="1" max="2147483647" step="1" disabled={busy} value={positionDraft.life} onChange={(event) => setPositionDraft({ ...positionDraft, life: event.target.value })} placeholder="可留空" /></Field>
              </div>
              <div className="tool-position-spec-fields">
                <Field label="刀片規格" className="tool-spec-field"><EditableCombo required disabled={busy} options={insertOptions} value={positionDraft.insert_spec} onChange={(value) => setPositionDraft({ ...positionDraft, insert_spec: value })} placeholder="搜尋刀片或輸入規格" /></Field>
                <Field label="刀柄規格" className="tool-spec-field"><EditableCombo required disabled={busy} options={holderOptions} value={positionDraft.holder_spec} onChange={(value) => setPositionDraft({ ...positionDraft, holder_spec: value })} placeholder="搜尋刀柄或輸入規格" /></Field>
              </div>
            </div>
            <div className="tool-change-actions"><button className="button tool-position-cancel" disabled={busy} type="button" onClick={() => setPositionDraft(null)}>取消</button><button className="button tool-position-save" disabled={busy} type="submit"><Save />儲存刀位</button></div>
          </form> : positions.length ? <ul className="tool-position-list" aria-label="刀位清單">{positions.map((item) => <li key={item.tool_number}>
            <button type="button" className="tool-position-option" aria-pressed={selectedTool === item.tool_number} disabled={busy || copyOpen}
              onClick={() => setSelectedTool(item.tool_number)}>
              <strong>{item.tool_number}</strong>
              <span className="tool-position-specs">
                <span className="tool-position-life">{item.default_life != null && `預設壽命 ${formatNumber(item.default_life)} 顆`}</span>
                <span>刀片 {item.insert_spec}</span><span>刀柄 {item.holder_spec}</span>
              </span>
            </button>
          </li>)}</ul> : <p className="option-help">請先設定刀號及規格，再登記換刀。</p>}
        </section>
        {copyOpen && <ToolPositionCopyModal productCode={productCode} machine={machine} positions={positions} sources={copySources} close={() => setCopyOpen(false)}
          save={async (source, overwrite) => {
            const result = await copyToolPositions(productCode, source, machine, overwrite)
            setData((current) => current && { ...current, positions: [...current.positions.filter((item) => !matchesCard(item)), ...result.positions] })
            setCopyOpen(false)
            setMessage({ text: result.changed ? `已由 ${source} 套用 ${formatNumber(result.changed)} 個刀位` : '本次沒有可套用的變更', location: 'positions' })
          }} />}
        <ToolChangeEntry key={JSON.stringify([productCode, machine])} positions={positions} disabled={busy || copyOpen || Boolean(editingRecord)} suggestedTool={suggestedTool}
          onSaving={(saving) => {
            setBusy(saving)
            if (saving) {
              setError('')
              setMessage(null)
            }
          }}
          onSaved={(records) => {
            if (!records.length) return
            const ids = new Set(records.map(({ id }) => id))
            setData((current) => current && { ...current, records: [...current.records.filter(({ id }) => !ids.has(id)), ...records] })
            setHistoryTool(''); setHistoryFrom(''); setHistoryTo('')
          }} />
        <section className="production-card tool-change-card tool-change-history" aria-labelledby="tool-change-history-heading">
          <div className="tool-change-card-head"><h3 id="tool-change-history-heading">歷史紀錄</h3><button type="button" className="button tool-history-export" disabled={busy || !history.length} onClick={() => void exportHistory()}><Download />下載</button></div>
          <div className="tool-change-fields">
            <Field label="刀號"><select disabled={busy} value={historyTool} onChange={(event) => setHistoryTool(event.target.value)}><option value="">全部刀號</option>{historyTools.map((number) => <option key={number}>{number}</option>)}</select></Field>
            <Field label="開始日期"><input type="date" max={historyTo || undefined} value={historyFrom} onChange={(event) => setHistoryFrom(event.target.value)} /></Field>
            <Field label="結束日期"><input type="date" min={historyFrom || undefined} value={historyTo} onChange={(event) => setHistoryTo(event.target.value)} /></Field>
          </div>
          {historyFrom && historyTo && historyFrom > historyTo ? <p className="form-error">開始日期不能晚於結束日期</p>
            : !history.length ? <p className="option-help">沒有符合條件的換刀紀錄。</p>
            : <table className="tool-history-table" role="table" aria-labelledby="tool-change-history-heading">
              <thead role="rowgroup">
                <tr role="row">
                  <th scope="col">刀號</th><th scope="col">壽命</th><th scope="col">機台</th><th scope="col">日期時間</th>
                  <th scope="col">原因</th><th scope="col">處置方式</th><th scope="col">刀片與刀柄</th><th scope="col">操作</th>
                </tr>
              </thead>
              <tbody role="rowgroup">
                {history.map((record) => <tr key={record.id} role="row">
                  <td className="tool-history-tool" role="cell"><strong>{record.tool_number}</strong></td>
                  <td className="tool-history-life" role="cell">{formatNumber(record.piece_count)} 顆</td>
                  <td className="tool-history-machine" role="cell">{record.machine}</td>
                  <td className="tool-history-date" role="cell">{formatDate(record.changed_on)} · {record.changed_time.slice(0, 5)}</td>
                  <td className="tool-history-reason" role="cell">
                    {record.reason} {TOOL_CHANGE_REASONS[record.reason]}{record.notes && <span className="tool-history-note">{record.notes}</span>}
                  </td>
                  <td className="tool-history-action" role="cell">{TOOL_CHANGE_ACTIONS[record.change_action]}</td>
                  <td className="tool-history-specs" role="cell">
                    <span>刀片 {record.insert_spec}</span><span>刀柄 {record.holder_spec}</span>
                  </td>
                  <td className="tool-history-controls" role="cell">
                    <div className="row-actions tool-change-history-actions">
                      <button type="button" aria-label={`編輯 ${record.tool_number} 的換刀紀錄`} title="編輯換刀紀錄" disabled={busy} onClick={() => { setError(''); setMessage(null); setEditingRecord(record) }}><Pencil aria-hidden="true" /></button>
                      <button type="button" className="danger-icon" aria-label={`刪除 ${record.tool_number} 的換刀紀錄`} title="刪除換刀紀錄" disabled={busy} onClick={() => void removeHistory(record)}><Trash2 aria-hidden="true" /></button>
                    </div>
                  </td>
                </tr>)}
              </tbody>
            </table>}
        </section>
        {editingRecord && <ToolChangeEditModal record={editingRecord} positions={positions} close={() => setEditingRecord(null)} save={async (input) => {
          const saved = await updateToolChange(editingRecord.id, input)
          setData((current) => current && { ...current, records: current.records.map((record) => record.id === saved.id ? saved : record) })
          if (historyTool === editingRecord.tool_number && historyTool !== saved.tool_number
            && !cardRecords.some((record) => record.id !== saved.id && record.tool_number === historyTool)) setHistoryTool('')
          setEditingRecord(null)
          setMessage({ text: `${saved.tool_number} 的換刀紀錄已更新`, location: 'page' })
        }} />}
      </>}
      {productCode && <ToolLifeAnalysis data={data} productCode={productCode} machine={machine} productionRecords={productionRecords} />}
    </>}
  </section>
}

function ToolChangeProductsModal({ close, confirmDelete }: { close: () => void; confirmDelete: ConfirmToolChangeDelete }) {
  const [data, setData] = useState<ToolChangeData | null>(null)
  const [value, setValue] = useState('')
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState('')
  const codes = data ? activeToolChangeProducts(data) : []

  useEffect(() => {
    let current = true
    void loadToolChanges().then((result) => { if (current) setData(result) }, (failure) => { if (current) setError(messageFor(failure)) })
    return () => { current = false }
  }, [])

  const add = async (event: FormEvent) => {
    event.preventDefault()
    if (!data || busy) return
    const code = toolChangeCode(value)
    if (codes.includes(code)) { setError('這個產品編號已存在'); return }
    setBusy(true); setError('')
    try {
      const saved = await createToolChangeProduct(code)
      setData((current) => current && {
        ...current, product_codes: [...(current.product_codes ?? []), saved],
        deleted_product_codes: (current.deleted_product_codes ?? []).filter((item) => item !== saved),
      })
      setValue('')
    } catch (failure) { setError(messageFor(failure)) }
    finally { setBusy(false) }
  }

  const remove = async (code: string) => {
    if (busy) return
    setBusy(true); setError('')
    try {
      const deleted = await confirmDelete('刪除換刀產品編號', `「${code}」會從產品選單移除，所有機台的換刀歷史紀錄將永久刪除。原有刀具配置會保留。`, () => deleteToolChangeProduct(code))
      if (deleted) setData((current) => current && {
        ...current, product_codes: (current.product_codes ?? []).filter((item) => item !== code),
        deleted_product_codes: [...new Set([...(current.deleted_product_codes ?? []), code])],
        records: current.records.filter((record) => record.product_code !== code),
      })
    } finally { setBusy(false) }
  }

  return <Modal title="換刀紀錄管理" close={() => { if (!busy) close() }}>
    {!data ? (error ? <p role="alert" className="form-error">{error}</p> : <PageSkeleton />) : <>
      <form onSubmit={(event) => void add(event)}>
        <Field label="產品編號"><input required disabled={busy} value={value} onChange={(event) => setValue(event.target.value)} /></Field>
        {error && <p role="alert" className="form-error">{error}</p>}
        <button type="submit" className="button primary option-add-button" disabled={busy || !value.trim()}><Plus />新增產品編號</button>
      </form>
      <div className="option-list-head"><span>目前的產品編號</span><small>{codes.length} 筆</small></div>
      {codes.length ? <ul className="tool-position-list">{codes.map((code) => <li key={code}>
        <strong>{code}</strong>
        <button type="button" className="button tool-change-action tool-change-icon tool-change-product-delete" aria-label={`刪除產品編號 ${code}`} title="刪除產品編號" disabled={busy} onClick={() => void remove(code)}><Trash2 aria-hidden="true" /></button>
      </li>)}</ul> : <p className="option-help">目前沒有換刀產品編號。</p>}
    </>}
  </Modal>
}

function ProductionSettingsPage({ optionsLoaded, openOption, confirmDelete }: {
  optionsLoaded: boolean; openOption: (type: ProductionOptionType) => void; confirmDelete: ConfirmToolChangeDelete
}) {
  const [showToolChangeProducts, setShowToolChangeProducts] = useState(false)
  return <section className="page-content production-system-page production-settings-page">
    <PageTitle eyebrow="PRODUCTION SETTINGS" title="基礎資料設定" />
    <div className="production-settings-grid">
      <button className="production-setting-card product-setting" type="button" disabled={!optionsLoaded} onClick={() => openOption('product')}>
        <Wrench /><span><strong>訂單管理</strong><small>管理產品編號、訂單數量與交期</small></span><Pencil />
      </button>
      <button className="production-setting-card machine-setting" type="button" disabled={!optionsLoaded} onClick={() => openOption('machine')}>
        <Wrench /><span><strong>機台管理</strong><small>機台基本資料與保養維修紀錄</small></span><Pencil />
      </button>
      <button className="production-setting-card" type="button" onClick={() => setShowToolChangeProducts(true)}>
        <ListPlus /><span><strong>換刀紀錄管理</strong><small>管理換刀紀錄卡的產品編號</small></span><Pencil />
      </button>
    </div>
    {showToolChangeProducts && <ToolChangeProductsModal close={() => setShowToolChangeProducts(false)} confirmDelete={confirmDelete} />}
  </section>
}

type ForecastReferenceOrder = { key: string; code: string; records: ForecastCapacityRecord[]; imported?: boolean }
const forecastWorkbookStorageKey = 'cnc-production-forecast-workbook-v1'

function readForecastWorkbookRecords(): ForecastCapacityRecord[] {
  try {
    const stored = JSON.parse(dataStorage.getItem(forecastWorkbookStorageKey) ?? '[]')
    return Array.isArray(stored) ? stored.filter((record) =>
      record && typeof record.product_code === 'string' && typeof record.machine === 'string'
      && typeof record.work_date === 'string' && typeof record.quantity === 'number'
      && Number.isInteger(record.quantity) && record.quantity > 0) : []
  } catch { return [] }
}

function groupForecastWorkbookOrders(records: ForecastCapacityRecord[]) {
  const orders = new Map<string, ForecastCapacityRecord[]>()
  for (const record of records) {
    const key = productionOrderKey(record.product_code)
    if (!key) continue
    const entries = orders.get(key)
    if (entries) entries.push(record)
    else orders.set(key, [record])
  }
  return orders
}

// 預估以完整編號區分訂單，舊資料只有產品編號時也可當作獨立的歷史來源。
function groupForecastHistory(productCode: string, records: ForecastCapacityRecord[]) {
  const selectedRecords: ForecastCapacityRecord[] = []
  const references = new Map<string, ForecastReferenceOrder>()
  const orderKey = productionOrderKey(productCode)
  if (!orderKey) return { selectedRecords, referenceOrders: [] }
  const productKey = productionPartKey(productCode)
  for (const record of records) {
    const key = productionOrderKey(record.product_code)
    if (!key) continue
    if (key === orderKey) {
      selectedRecords.push(record)
    } else if (productionPartKey(record.product_code) === productKey) {
      const reference = references.get(key)
      if (reference) reference.records.push(record)
      else references.set(key, { key, code: record.product_code.trim(), records: [record] })
    }
  }
  return { selectedRecords, referenceOrders: [...references.values()].sort((a, b) => a.code.localeCompare(b.code, 'zh-TW')) }
}

function ProductionForecastPage({ records, productCodes, orders, loading, canImport }: { records: ProductionRecord[]; productCodes: string[]; orders: ProductionOption[]; loading: boolean; canImport: boolean }) {
  const [productCode, setProductCode] = useState(readForecastProductSelection)
  const [stage, setStage] = useState<ProductionStage | null>(null)
  const [importedRecords, setImportedRecords] = useState(() => canImport && isLocalDataMode ? readForecastWorkbookRecords() : [])
  const [workbookReady, setWorkbookReady] = useState(isLocalDataMode)
  const [workbookSyncError, setWorkbookSyncError] = useState('')
  const [importingWorkbook, setImportingWorkbook] = useState(false)
  const [workbookStatus, setWorkbookStatus] = useState<{ text: string; error?: boolean; autoHide?: boolean } | null>(null)
  const workbookInput = useRef<HTMLInputElement>(null)
  const workbookBusy = useRef(false)
  useEffect(() => {
    if (!workbookStatus?.autoHide) return
    const timer = window.setTimeout(() => {
      setWorkbookStatus((current) => current === workbookStatus ? null : current)
    }, 3000)
    return () => window.clearTimeout(timer)
  }, [workbookStatus])
  useEffect(() => {
    if (!canImport || isLocalDataMode) return
    let active = true
    const loadWorkbook = async () => {
      try {
        const legacy = groupForecastWorkbookOrders(readForecastWorkbookRecords())
        // 只補上雲端尚未處理的訂單，保留其他裝置已更新或移除的結果。
        await saveForecastExcelOrders(legacy, true)
        const records = await loadForecastExcelRecords()
        if (!active) return
        if (legacy.size) {
          try { dataStorage.removeItem(forecastWorkbookStorageKey) }
          catch { /* 保留舊資料也可安全重試，雲端已有的訂單不會被覆蓋。 */ }
        }
        setImportedRecords(records)
        setWorkbookReady(true)
      } catch (error) {
        if (!active) return
        const code = (error as { code?: string })?.code
        setWorkbookSyncError(code === 'PGRST205' || code === '42P01'
          ? 'Excel 歷史訂單尚未啟用雲端同步。'
          : `無法同步 Excel 歷史訂單，請重新開啟預估頁再試。${messageFor(error)}`)
      }
    }
    void loadWorkbook()
    return () => { active = false }
  }, [canImport])
  const officialOrderKeys = useMemo(() => new Set(productCodes.map(productionOrderKey)), [productCodes])
  const history = useMemo(() => {
    const official = groupForecastHistory(productCode, records)
    if (!canImport || !importedRecords.length) return official
    const imported = groupForecastHistory(productCode, importedRecords.filter((record) => !officialOrderKeys.has(productionOrderKey(record.product_code))))
    return {
      selectedRecords: official.selectedRecords,
      referenceOrders: [
        ...official.referenceOrders,
        ...imported.referenceOrders.map((reference) => ({ ...reference, imported: true })),
      ].sort((a, b) => a.code.localeCompare(b.code, 'zh-TW')),
    }
  }, [canImport, importedRecords, officialOrderKeys, productCode, records])
  const orderStages = useMemo(() => getRecordedProductionStages(history.selectedRecords), [history])
  const availableStages = useMemo(() => {
    if (orderStages.length === 1 && orderStages[0] === 'single') return orderStages
    // 本訂單有半成品或尚無紀錄時，可參考同產品歷史訂單的加工類型。
    return getRecordedProductionStages([...history.selectedRecords, ...history.referenceOrders.flatMap((order) => order.records)])
  }, [history, orderStages])
  const selectedStage = stage && availableStages.includes(stage) ? stage : orderStages[0] ?? availableStages[0] ?? 'single'
  const { selectedRecords, referenceOrders } = useMemo(() => {
    const recordsForStage = (entries: ForecastCapacityRecord[]) => entries.filter((record) => productionStageOf(record.process_stage) === selectedStage)
    return {
      selectedRecords: recordsForStage(history.selectedRecords),
      referenceOrders: history.referenceOrders
        .map((order) => ({ ...order, records: recordsForStage(order.records) }))
        .filter((order) => order.records.length > 0),
    }
  }, [history, selectedStage])
  /* 「訂單完工預估」的「產品編號」：切換功能、瀏覽器分頁或重新整理後保留上次選擇。 */
  useEffect(() => {
    if (!productCode || productCodes.includes(productCode)) saveForecastProductSelection(productCode)
  }, [productCode, productCodes])
  useEffect(() => {
    if (loading || !productCode || productCodes.includes(productCode)) return
    setProductCode(productCodes.find((code) => code.toLowerCase() === productCode.toLowerCase()) ?? '')
  }, [loading, productCode, productCodes])

  const saveForecastWorkbookRecords = async (changes: Map<string, ForecastCapacityRecord[] | null>) => {
    const current = isLocalDataMode ? readForecastWorkbookRecords() : importedRecords
    const next = current.filter((record) => !changes.has(productionOrderKey(record.product_code)))
    for (const records of changes.values()) if (records) next.push(...records)
    if (isLocalDataMode) {
      try { dataStorage.setItem(forecastWorkbookStorageKey, JSON.stringify(next)) }
      catch { throw new Error('無法更新此瀏覽器的 Excel 參考資料，請確認瀏覽器允許儲存。') }
    } else await saveForecastExcelOrders(changes)
    setImportedRecords(next)
  }

  const importForecastWorkbook = async (file?: File) => {
    if (!file || !canImport || !productCode || !workbookReady || workbookBusy.current) return
    workbookBusy.current = true
    setImportingWorkbook(true)
    setWorkbookStatus(null)
    try {
      const { parseForecastHistoryWorkbook } = await import('./lib/adminDataWorkbook')
      const parsed = await parseForecastHistoryWorkbook(file)
      const matching = parsed.filter((record) => productionPartKey(record.product_code) === productionPartKey(productCode))
      if (!matching.length) throw new Error('Excel 裡沒有與目前產品相同的歷史訂單。')
      const accepted = matching.filter((record) => !officialOrderKeys.has(productionOrderKey(record.product_code)))
      if (!accepted.length) throw new Error('Excel 內符合的訂單已存在於系統，請直接勾選歷史訂單。')
      const importedOrders = groupForecastWorkbookOrders(accepted)
      const skipped = new Set(matching.filter((record) => officialOrderKeys.has(productionOrderKey(record.product_code)))
        .map((record) => productionOrderKey(record.product_code)))
      await saveForecastWorkbookRecords(importedOrders)
      setWorkbookStatus({ text: `已匯入 ${formatNumber(importedOrders.size)} 筆歷史訂單、${formatNumber(accepted.length)} 筆加工紀錄。${skipped.size ? ` 已略過 ${formatNumber(skipped.size)} 筆系統內已有的訂單。` : ''}` })
    } catch (error) {
      setWorkbookStatus({ text: messageFor(error), error: true })
    } finally {
      workbookBusy.current = false
      setImportingWorkbook(false)
    }
  }
  const removeForecastWorkbookOrder = async (reference: ForecastReferenceOrder) => {
    if (!canImport || !reference.imported || !workbookReady || workbookBusy.current) return false
    workbookBusy.current = true
    setImportingWorkbook(true)
    try {
      await saveForecastWorkbookRecords(new Map([[reference.key, null]]))
      setWorkbookStatus({ text: `已移除「${reference.code}」的 Excel 參考資料。`, autoHide: true })
      return true
    } catch (error) {
      setWorkbookStatus({ text: messageFor(error), error: true })
      return false
    } finally {
      workbookBusy.current = false
      setImportingWorkbook(false)
    }
  }
  const importControls = canImport ? <div className="forecast-reference-import">
    <input ref={workbookInput} type="file" accept=".xlsx,.xls" hidden onChange={(event) => {
      const file = event.currentTarget.files?.[0]
      event.currentTarget.value = ''
      void importForecastWorkbook(file)
    }} />
    <button type="button" className="button forecast-reference-import-button" disabled={!workbookReady || importingWorkbook} onClick={() => workbookInput.current?.click()}>
      <FileUp aria-hidden="true" />匯入 Excel
    </button>
    <small>需含「加工數量」工作表</small>
    {workbookStatus && <p className={workbookStatus.error ? 'form-error' : undefined} role={workbookStatus.error ? 'alert' : 'status'}>{workbookStatus.text}</p>}
  </div> : null

  return <section className="page-content production-system-page production-forecast-page">
    <PageTitle eyebrow="ORDER FORECAST" title="訂單完工預估" />
    <div className="production-tool-page-card forecast-workspace">
      <div className="forecast-order-controls">
        <label className="forecast-setting"><span>產品訂單</span><select id="forecast-product-code" value={productCode} onChange={(event) => { setProductCode(event.target.value); setStage(null); setWorkbookStatus(null) }} disabled={loading || importingWorkbook}><option value="">請選擇產品訂單</option><ProductionOrderSelectOptions productCodes={productCodes} orders={orders} /></select></label>
        {!loading && availableStages.length > 0 && <label className="forecast-setting"><span>加工類型</span><select id="forecast-stage" value={selectedStage} disabled={importingWorkbook} onChange={(event) => setStage(event.target.value as ProductionStage)}><ProductionStageOptions stages={availableStages} /></select></label>}
      </div>
      {canImport && !workbookReady && (workbookSyncError
        ? <p className="form-error" role="alert">{workbookSyncError}</p>
        : <p className="form-message" role="status">正在同步 Excel 歷史訂單…</p>)}
      {loading ? <PageSkeleton /> : productCode ? <OrderForecastPanel key={productionStageKey(productCode, selectedStage)}
        productCode={productCode} stage={selectedStage} records={selectedRecords} referenceOrders={referenceOrders}
        importControls={importControls} removeImportedOrder={canImport ? removeForecastWorkbookOrder : undefined}
        importingWorkbook={importingWorkbook} order={orders.find((entry) => productionOrderKey(entry.value) === productionOrderKey(productCode))} /> : null}
    </div>
  </section>
}

function ProductionDataManagementPage({ records, productCodes, orders, loading, onDeleteProductRecords }: { records: ProductionRecord[]; productCodes: string[]; orders: ProductionOption[]; loading: boolean; onDeleteProductRecords: (productCode: string, count: number) => Promise<boolean> }) {
  const [productCode, setProductCode] = useState('')
  const [deleting, setDeleting] = useState(false)
  const [exporting, setExporting] = useState(false)
  const [actionError, setActionError] = useState('')
  const selectedRecords = useMemo(() => records
    .filter((record) => record.product_code.toLowerCase() === productCode.toLowerCase())
    .sort((a, b) => `${a.work_date}-${a.machine}-${a.created_at}-${a.id}`.localeCompare(`${b.work_date}-${b.machine}-${b.created_at}-${b.id}`, 'zh-Hant')), [records, productCode])
  const recordCount = selectedRecords.length
  const stageGroups = useMemo(() => groupProductionRecords(selectedRecords), [selectedRecords])
  const downloadExcel = async () => {
    if (!productCode || !selectedRecords.length) return
    setExporting(true); setActionError('')
    try {
      const { exportProductionXlsx } = await import('./lib/exportProductionXlsx')
      await exportProductionXlsx(productCode, selectedRecords)
    }
    catch (error) { setActionError(`Excel 產生失敗：${messageFor(error)}`) }
    finally { setExporting(false) }
  }
  const removeSelectedProduct = async () => {
    if (!productCode) return
    setDeleting(true); setActionError('')
    try {
      if (await onDeleteProductRecords(productCode, recordCount)) setProductCode('')
    } finally { setDeleting(false) }
  }
  return <section className="page-content production-system-page production-delete-page">
    <PageTitle eyebrow="DATA EXPORT & DELETE" title="資料匯出與刪除" />
    <div className="production-card production-tool-page-card production-delete-card">
      <div className="production-field-row"><label>產品編號</label><select value={productCode} onChange={(event) => { setProductCode(event.target.value); setActionError('') }} disabled={loading || deleting || exporting}><option value="">請選擇產品編號</option><ProductionOrderSelectOptions productCodes={productCodes} orders={orders} /></select></div>
      <div className="production-data-actions">
        <button className="query-button export" type="button" onClick={() => void downloadExcel()} disabled={!productCode || !recordCount || loading || deleting || exporting}><Download />{exporting ? '產生中…' : '下載 EXCEL'}</button>
        <button className="query-button danger" type="button" onClick={() => void removeSelectedProduct()} disabled={!productCode || loading || deleting || exporting}><Trash2 />{deleting ? '刪除中…' : `永久刪除${productCode ? `（${recordCount} 筆）` : ''}`}</button>
      </div>
      {actionError && <div className="form-error production-error">{actionError}</div>}
      <div className="production-delete-warning"><Trash2 /><div><strong>刪除會永久移除產品編號與全部加工紀錄</strong><span>{isTestMode ? '下載及刪除都只處理目前分頁的測試資料。' : '「下載 EXCEL」只會下載資料，不會修改雲端內容；「永久刪除」仍需輸入登入密碼確認。'}</span></div></div>
    </div>
    {loading ? <PageSkeleton /> : productCode ? <div className="production-results production-export-preview">
      <div className="result-title"><span>產品編號</span><strong>{productCode.trim().toUpperCase()}</strong><small>全部加工紀錄・共 {formatNumber(recordCount)} 筆</small></div>
      {selectedRecords.length === 0 ? <div className="production-empty"><ClipboardList />此產品目前沒有加工紀錄，仍可永久刪除產品編號</div> : stageGroups.map(({ stage, results }) => <section key={stage} aria-label={PRODUCTION_STAGES[stage]}>
        <div className="result-title"><strong>{PRODUCTION_STAGES[stage]}</strong></div>
        <div className="production-table-wrap"><table className="production-table production-export-preview-table"><thead><tr><th>日期</th><th>機台</th><th>時</th><th>分</th><th>數量</th><th>總時間</th><th className="production-overtime-column">加班</th><th className="production-notes-column">備註</th></tr></thead><tbody>{results.map((record) => <tr key={record.id}><td>{formatDate(record.work_date)}</td><td>{record.machine}</td><td>{record.hours}</td><td>{record.minutes}</td><td>{formatNumber(record.quantity)}</td><td>{formatNumber(record.total_minutes)}</td><td className="production-overtime-column">{PRODUCTION_OVERTIME[record.overtime ?? 'none']}</td><td className="production-notes-column">{record.notes || '—'}</td></tr>)}</tbody></table></div>
        <ProductionTotals totals={calculateProductionTotals(results)} />
      </section>)}
    </div> : <div className="production-card production-tool-placeholder production-data-placeholder"><FileSpreadsheet />請先選擇產品編號，即可預覽全部資料</div>}
  </section>
}

function ProductionEditor({ title, standalone, close, children }: { title: string; standalone: boolean; close: () => void; children: ReactNode }) {
  return standalone ? <ProductionEditorPage title={title}>{children}</ProductionEditorPage>
    : <Modal title={title} size="production-machine-dialog" close={close}>{children}</Modal>
}

function ProductionEditorPage({ title, children }: { title: string; children: ReactNode }) {
  const pageRef = useRef<HTMLElement>(null)
  const headingRef = useRef<HTMLHeadingElement>(null)
  const headingId = useId()
  const [returnPosition] = useState(() => ({ top: window.scrollY, control: document.activeElement }))

  useLayoutEffect(() => {
    const page = pageRef.current
    if (!page) return
    const sourcePage = page.previousElementSibling
    window.scrollTo(0, 0)
    headingRef.current?.focus({ preventScroll: true })

    const viewport = window.visualViewport
    const header = page.closest('main')?.querySelector('.mobile-header')
    const footer = page.querySelector('.production-record-form .production-machine-dialog-footer')
    let focusedField: HTMLElement | null = null
    let scrollTimer = 0
    let waitForKeyboardUntil = 0

    const scheduleFieldScroll = (delay: number) => {
      window.clearTimeout(scrollTimer)
      scrollTimer = window.setTimeout(() => {
        if (!focusedField || document.activeElement !== focusedField || (viewport && viewport.scale !== 1)) return
        const visibleTop = viewport?.offsetTop ?? 0
        const visibleHeight = viewport?.height ?? window.innerHeight
        if (focusedField.matches('textarea') && footer) {
          // 備註使用文字鍵盤，讓整列儲存及取消停在 iPhone 欄位切換工具列上方。
          const toolbarSpace = parseFloat(window.getComputedStyle(page).getPropertyValue('--production-editor-toolbar-space')) || 0
          const footerLimit = visibleTop + visibleHeight - toolbarSpace
          const distance = footer.getBoundingClientRect().bottom - footerLimit
          if (distance > 2) window.scrollBy(0, Math.ceil(distance))
          return
        }
        const headerBottom = header?.getBoundingClientRect().bottom ?? 0
        const targetTop = focusedField.matches('.production-report-quantity')
          ? Math.max(visibleTop, headerBottom) + 16
          : Math.max(visibleTop + visibleHeight * 0.25, headerBottom + 12)
        const distance = focusedField.getBoundingClientRect().top - targetTop
        if (Math.abs(distance) > 8) window.scrollBy(0, distance)
      }, delay)
    }

    const activateField = (event: Event) => {
      const field = event.target
      if (!(field instanceof HTMLElement) || !field.matches('textarea, input[type="number"], input[inputmode="numeric"]')
        || !field.closest('.production-record-form')) return
      focusedField = field
      // 等手機鍵盤展開後再定位工時、數量或備註，原生日期和選單使用系統原本的行為。
      waitForKeyboardUntil = performance.now() + 800
      scheduleFieldScroll(320)
    }
    const cancelFieldScroll = () => {
      window.clearTimeout(scrollTimer)
      focusedField = null
    }
    const updateViewport = () => {
      if (viewport) {
        const overlap = document.documentElement.clientHeight - viewport.height
        // 鍵盤只縮小可視區時，讓頁尾按鈕仍能往上捲到鍵盤上方。
        const space = viewport.scale === 1 && overlap >= 120 ? Math.ceil(overlap) : 0
        page.style.setProperty('--production-editor-keyboard-space', `${space}px`)
      }
      if (focusedField && performance.now() < waitForKeyboardUntil) scheduleFieldScroll(120)
    }
    const followNotesViewport = () => {
      // iOS 有時先縮小可視區，再平移畫面；只在備註鍵盤展開期間補算位置。
      if (focusedField?.matches('textarea') && performance.now() < waitForKeyboardUntil) scheduleFieldScroll(120)
    }
    updateViewport()
    page.addEventListener('focusin', activateField)
    page.addEventListener('click', activateField)
    page.addEventListener('focusout', cancelFieldScroll)
    page.addEventListener('touchmove', cancelFieldScroll, { passive: true })
    page.addEventListener('wheel', cancelFieldScroll, { passive: true })
    viewport?.addEventListener('resize', updateViewport)
    viewport?.addEventListener('scroll', followNotesViewport)
    window.addEventListener('resize', updateViewport)
    return () => {
      cancelFieldScroll()
      page.removeEventListener('focusin', activateField)
      page.removeEventListener('click', activateField)
      page.removeEventListener('focusout', cancelFieldScroll)
      page.removeEventListener('touchmove', cancelFieldScroll)
      page.removeEventListener('wheel', cancelFieldScroll)
      viewport?.removeEventListener('resize', updateViewport)
      viewport?.removeEventListener('scroll', followNotesViewport)
      window.removeEventListener('resize', updateViewport)
      window.requestAnimationFrame(() => {
        if (page.isConnected || !sourcePage?.getClientRects().length) return
        const { top, control } = returnPosition
        if (control instanceof HTMLElement && sourcePage.contains(control) && control.getClientRects().length) {
          control.focus({ preventScroll: true })
        }
        window.scrollTo(0, top)
      })
    }
  }, [returnPosition])

  return <section ref={pageRef} className="page-content production-system-page production-editor-page" aria-labelledby={headingId}>
    <h1 id={headingId} ref={headingRef} tabIndex={-1}>{title}</h1>
    <div className="production-machine-dialog production-editor-card">{children}</div>
  </section>
}

function ProductionRecordEditor({ record, productCodes, orders, machines, standalone, close, save }: { record: ProductionRecord; productCodes: string[]; orders: ProductionOption[]; machines: string[]; standalone: boolean; close: () => void; save: (input: ProductionInput, completed: boolean, reopenCompletedOn?: string) => Promise<void> }) {
  const [form, setForm] = useState<ProductionInput>({
    work_date: record.work_date,
    product_code: record.product_code,
    process_stage: productionStageOf(record.process_stage),
    machine: record.machine,
    hours: record.hours,
    minutes: record.minutes,
    quantity: record.quantity,
    overtime: record.overtime ?? 'none',
    notes: record.notes,
  })
  const [completion, setCompletion] = useState(emptyProductionCompletion)
  const [calculator, setCalculator] = useState(false)
  const [busy, setBusy] = useState(false)
  const [formError, setFormError] = useState('')
  const productCode = productionOrderKey(form.product_code)
  const completionDate = orders.find((order) => productionOrderKey(order.value) === productCode)?.completed_on ?? undefined
  const markCompleted = completion.completed && !completionDate && !completion.reopenCompletedOn
  const availableProductCodes = productCodes.includes(form.product_code) ? productCodes : [...productCodes, form.product_code]
  const availableMachines = machines.includes(form.machine) ? machines : [form.machine, ...machines]

  const submit = async (event: FormEvent) => {
    event.preventDefault(); setFormError('')
    if (busy) return
    if (!form.product_code.trim() || !form.machine.trim()) { setFormError('請選擇產品編號與機台'); return }
    if (!Number.isInteger(form.hours) || form.hours < 0 || !Number.isInteger(form.minutes) || form.minutes < 0 || form.minutes > 59) { setFormError('工時格式不正確，分鐘需介於 0 到 59'); return }
    if (form.hours * 60 + form.minutes <= 0) { setFormError('加工時間必須大於 0 分鐘'); return }
    if (!Number.isInteger(form.quantity) || form.quantity <= 0) { setFormError('加工數量必須是大於 0 的整數'); return }
    if (markCompleted && form.work_date > todayInTaipei()) { setFormError('完工日期不能晚於今天'); return }
    setBusy(true)
    try { await save({ ...form, product_code: productCode, machine: form.machine.trim().toUpperCase() }, markCompleted, completion.reopenCompletedOn) }
    catch (error) { setFormError(messageFor(error)); setBusy(false) }
  }

  const calculatorDialog = calculator && <ProductionTimeCalculatorModal initialHours={form.hours} initialMinutes={form.minutes}
    close={() => setCalculator(false)} apply={(hours, minutes) => {
      setForm((current) => ({ ...current, hours, minutes }))
      setCalculator(false)
    }} />

  if (calculator && !standalone) return calculatorDialog

  return <ProductionEditor title="編輯加工紀錄" standalone={standalone} close={() => { if (!busy) close() }}>
    <form className="production-machine-modal-form production-record-form" onSubmit={submit} onKeyDown={preventInputEnterSubmit}>
      <div className="production-machine-dialog-body">
        <Field label="加工日期"><input required type="date" value={form.work_date} disabled={busy} onChange={(event) => setForm({ ...form, work_date: event.target.value })} /></Field>
        <Field label="產品編號"><select required value={form.product_code} disabled={busy} onChange={(event) => {
          setForm({ ...form, product_code: event.target.value }); setCompletion(emptyProductionCompletion)
        }}>{availableProductCodes.map((value) => <option key={value} value={value}>{value}</option>)}</select></Field>
        <ProductionStageField stage={form.process_stage} disabled={busy} onChange={(stage) => setForm({ ...form, process_stage: stage })} />
        <Field label="機台"><select required value={form.machine} disabled={busy} onChange={(event) => setForm({ ...form, machine: event.target.value })}>
          {availableMachines.map((value) => <option key={value} value={value}>{value}</option>)}
        </select></Field>
        <ProductionDurationFields
          hoursInput={<input aria-label="加工時數" required type="number" inputMode="numeric" min="0" step="1" value={form.hours} disabled={busy} onChange={(event) => setForm({ ...form, hours: Math.max(0, Number(event.target.value)) })} />}
          minutesInput={<input aria-label="加工分鐘" required type="number" inputMode="numeric" min="0" max="59" step="1" value={form.minutes} disabled={busy} onChange={(event) => setForm({ ...form, minutes: Math.max(0, Number(event.target.value)) })} />}
          totalMinutes={form.hours * 60 + form.minutes}
        />
        <Field label="數量"><input className="production-report-quantity" required type="number" inputMode="numeric" min="1" step="1" value={form.quantity} disabled={busy} onChange={(event) => setForm({ ...form, quantity: Math.max(0, Number(event.target.value)) })} /></Field>
        <ProductionOvertimeField value={form.overtime} disabled={busy} onChange={(overtime) => setForm({ ...form, overtime })} />
        <Field label="備註"><textarea rows={2} value={form.notes} disabled={busy} onChange={(event) => setForm({ ...form, notes: event.target.value })} /></Field>
        <div className="production-entry-report-tools">
          <ProductionCompletionToggle selected={completion.completed} recorded={Boolean(completionDate)}
            reopening={Boolean(completion.reopenCompletedOn)} disabled={busy}
            onToggle={() => setCompletion((current) => toggleProductionCompletion(current, completionDate))} />
          <button className="button secondary" type="button" disabled={busy} onClick={() => setCalculator(true)}>工時計算</button>
        </div>
        {formError && <p className="form-error" role="alert">{formError}</p>}
      </div>
      <div className="production-machine-dialog-footer">
        <button className="button primary" type="submit" disabled={busy}>{busy ? '儲存中…' : '儲存修改'}</button>
        <button className="button production-machine-cancel" type="button" disabled={busy} onClick={close}>取消</button>
      </div>
    </form>
    {calculatorDialog}
  </ProductionEditor>
}

function ProductionTimeCalculatorModal({ initialHours, initialMinutes, close, apply }: { initialHours: number; initialMinutes: number; close: () => void; apply: (hours: number, minutes: number) => void }) {
  const [values, setValues] = useState({ totalHours: initialHours, totalMinutes: initialMinutes, deductHours: 0, deductMinutes: 0 })
  const [result, setResult] = useState<{ hours: number; minutes: number } | null>(null)
  const [error, setError] = useState('')
  const calculate = () => {
    setError('')
    const inputs = [values.totalHours, values.totalMinutes, values.deductHours, values.deductMinutes]
    if (inputs.some((value) => !Number.isInteger(value) || value < 0)) { setResult(null); setError('工時只能輸入 0 以上的整數'); return }
    if (values.totalMinutes > 59 || values.deductMinutes > 59) { setResult(null); setError('分鐘需介於 0 到 59'); return }
    const difference = values.totalHours * 60 + values.totalMinutes - values.deductHours * 60 - values.deductMinutes
    if (difference <= 0) { setResult(null); setError('總工時必須大於扣除工時'); return }
    setResult({ hours: Math.floor(difference / 60), minutes: difference % 60 })
  }
  return <Modal title="加工時間計算" close={close} size="time-tool-modal">
    <p className="modal-intro">這裡計算的是工時長度相減，例如 11 小時 5 分減去 3 小時 10 分，結果是 7 小時 55 分。</p>
    <div className="duration-calculation modal-calculation">
      <div className="duration-row"><strong>總工時</strong><label><input type="number" inputMode="numeric" pattern="[0-9]*" min="0" step="1" value={values.totalHours || ''} onChange={(e) => { setValues({ ...values, totalHours: Math.max(0, Number(e.target.value)) }); setResult(null) }} aria-label="總工時小時" /><span>時</span></label><label><input type="number" inputMode="numeric" pattern="[0-9]*" min="0" max="59" step="1" value={values.totalMinutes || ''} onChange={(e) => { setValues({ ...values, totalMinutes: Math.max(0, Number(e.target.value)) }); setResult(null) }} aria-label="總工時分鐘" /><span>分</span></label></div>
      <div className="duration-operator">減去</div>
      <div className="duration-row"><strong>扣除工時</strong><label><input type="number" inputMode="numeric" pattern="[0-9]*" min="0" step="1" value={values.deductHours || ''} onChange={(e) => { setValues({ ...values, deductHours: Math.max(0, Number(e.target.value)) }); setResult(null) }} aria-label="扣除工時小時" /><span>時</span></label><label><input type="number" inputMode="numeric" pattern="[0-9]*" min="0" max="59" step="1" value={values.deductMinutes || ''} onChange={(e) => { setValues({ ...values, deductMinutes: Math.max(0, Number(e.target.value)) }); setResult(null) }} aria-label="扣除工時分鐘" /><span>分</span></label></div>
      <button className="button calculator-button" type="button" onClick={calculate}><Calculator />計算實際工時</button>
    </div>
    {error && <div className="form-error production-error modal-tool-error">{error}</div>}
    <div className={`time-result ${result ? 'has-result' : ''}`}><span>計算結果</span><strong>{result ? `${result.hours} 小時 ${result.minutes} 分` : '尚未計算'}</strong></div>
    <div className="modal-tool-actions"><button className="button" type="button" onClick={close}>取消</button><button className="button primary" type="button" disabled={!result} onClick={() => result && apply(result.hours, result.minutes)}><Save />套用實際工時</button></div>
  </Modal>
}

const forecastDateDisplay = new Intl.DateTimeFormat('zh-TW', { dateStyle: 'long', timeZone: 'UTC' })

function ForecastDateField({ label, value, min, max, onChange }: { label: string; value: string; min?: string; max?: string; onChange: (value: string) => void }) {
  const date = new Date(`${value}T00:00:00Z`)
  const dateText = Number.isNaN(date.getTime()) ? '選擇日期' : forecastDateDisplay.format(date)
  return <label className="forecast-setting">
    <span>{label}</span>
    <span className="forecast-date-control">
      <span className="forecast-date-value" aria-hidden="true">{dateText}</span>
      <CalendarDays className="forecast-date-icon" aria-hidden="true" />
      <input type="date" min={min} max={max} value={value} onChange={(event) => onChange(event.target.value)} />
    </span>
  </label>
}

/* 產能樣本、預計完工日及交期評估共用星期一至星期五的工作日規則。 */
function isForecastWorkDay(date: Date) {
  const weekday = date.getDay()
  return weekday >= 1 && weekday <= 5 && !isTaiwanPublicHoliday(localDateValue(date))
}

function forecastWorkRecords(records: ForecastCapacityRecord[], from: string, to: string) {
  return records.filter(({ work_date }) => {
    if ((from && work_date < from) || (to && work_date > to)) return false
    return isForecastWorkDay(parseLocalDate(work_date))
  })
}

function summarizeForecastCapacity(records: ForecastCapacityRecord[]) {
  const dailyMap = new Map<string, { quantity: number; machines: Set<string> }>()
  const machinesUsed = new Set<string>()
  let capacitySampleQuantity = 0
  for (const record of records) {
    const day = dailyMap.get(record.work_date) ?? { quantity: 0, machines: new Set<string>() }
    day.quantity += record.quantity
    day.machines.add(record.machine)
    machinesUsed.add(record.machine)
    dailyMap.set(record.work_date, day)
    capacitySampleQuantity += record.quantity
  }
  const dailySamples = [...dailyMap.values()].map(({ quantity, machines }) => ({ quantity, machineCount: machines.size }))
  const totalMachineDays = dailySamples.reduce((sum, sample) => sum + sample.machineCount, 0)
  return {
    historyDays: dailySamples.length,
    capacitySampleQuantity,
    dailySamples,
    machineCount: machinesUsed.size,
    averageQuantityPerMachineDay: totalMachineDays ? capacitySampleQuantity / totalMachineDays : 0,
  }
}

function forecastDailyCapacity(history: ReturnType<typeof summarizeForecastCapacity>, machineCount: number) {
  const matchingDays = history.dailySamples.filter((sample) => sample.machineCount === machineCount)
  const dailyQuantity = matchingDays.length
    ? matchingDays.reduce((sum, sample) => sum + sample.quantity, 0) / matchingDays.length
    : history.averageQuantityPerMachineDay * Math.max(machineCount, 0)
  return { dailyQuantity, matchingDays: matchingDays.length }
}

function OrderForecastPanel({ productCode, stage, records, referenceOrders, order, importControls, importingWorkbook, removeImportedOrder }: {
  productCode: string; stage: ProductionStage; records: ForecastCapacityRecord[]; referenceOrders: ForecastReferenceOrder[]
  order?: ProductionOption; importControls: ReactNode; importingWorkbook: boolean
  removeImportedOrder?: (reference: ForecastReferenceOrder) => Promise<boolean>
}) {
  const totalCompletedQuantity = useMemo(() => records.reduce((sum, record) => sum + record.quantity, 0), [records])
  const draftCode = stage === 'single' ? productCode : productionStageKey(productCode, stage)
  const storedDraft = useMemo(() => readForecastDraft(draftCode), [draftCode])
  const referenceList = useRef<HTMLDetailsElement>(null)
  const referenceSummary = useRef<HTMLElement>(null)
  const desktopOnlyReferences = referenceOrders.length === 0 && importControls ? ' forecast-reference-import-only' : ''
  const [referenceOrderKeys, setReferenceOrderKeys] = useState(storedDraft?.referenceOrderKeys ?? [])
  const selectedReferences = useMemo(() => referenceOrders.filter((reference) => referenceOrderKeys.includes(reference.key)), [referenceOrders, referenceOrderKeys])
  const historyRecords = useMemo(() => [...records, ...selectedReferences.flatMap((reference) => reference.records)], [records, selectedReferences])
  const orderQuantity = order?.order_quantity ?? 0
  const dueDate = order?.due_date ?? ''
  const [capacityScope, setCapacityScope] = useState<ForecastCapacityScope>(storedDraft?.capacityScope ?? 'all')
  const [overtimeScope, setOvertimeScope] = useState<ForecastOvertimeScope>(storedDraft?.overtimeScope ?? 'all')
  const [historyFrom, setHistoryFrom] = useState(storedDraft?.historyFrom ?? '')
  const [historyTo, setHistoryTo] = useState(storedDraft?.historyTo ?? '')
  const [startDate, setStartDate] = useState(storedDraft?.startDate ?? '')
  const changeCapacityScope = (scope: ForecastCapacityScope) => {
    if (scope === 'range') {
      const end = todayInTaipei()
      // 從今天以前可採樣的加工日往回數，同一天的多筆登記只算一天。
      const workDates = [...new Set(forecastWorkRecords(historyRecords, '', end)
        .map((record) => record.work_date)
        .filter((date) => date < end))].sort().reverse()
      setHistoryFrom(workDates[Math.min(5, workDates.length) - 1] ?? end)
      setHistoryTo(end)
    }
    setCapacityScope(scope)
  }
  const toggleReferenceOrder = (key: string, checked: boolean) => {
    setReferenceOrderKeys((current) => checked ? [...current, key] : current.filter((value) => value !== key))
  }
  const useHistoryRange = capacityScope === 'range'
  const historyRangeInvalid = useHistoryRange && Boolean(historyFrom && historyTo && historyFrom > historyTo)
  const from = useHistoryRange ? historyFrom : ''
  const to = useHistoryRange ? historyTo : ''
  const workRecords = useMemo(() => forecastWorkRecords(historyRecords, from, to), [historyRecords, from, to])
  const capacityHistory = useMemo(() => {
    const capacityRecords = workRecords.filter((record) => {
      const overtime = record.overtime ?? 'none'
      return overtimeScope === 'all' || overtime === overtimeScope || (overtimeScope === 'overtime' && overtime !== 'none')
    })
    const history = summarizeForecastCapacity(capacityRecords)
    const machineCountFrequency = new Map<number, number>()
    history.dailySamples.forEach((sample) => machineCountFrequency.set(sample.machineCount, (machineCountFrequency.get(sample.machineCount) || 0) + 1))
    const defaultMachineCount = [...machineCountFrequency.entries()].sort((left, right) => right[1] - left[1] || left[0] - right[0])[0]?.[0] || 1
    return { ...history, defaultMachineCount }
  }, [workRecords, overtimeScope])
  const referenceCapacities = useMemo(() => referenceOrders.map((reference) => ({
    ...reference,
    orderWorkDays: new Set(reference.records.map((record) => record.work_date)).size,
    capacities: productionOvertimeChoices.map((overtime) => ({
      overtime,
      history: summarizeForecastCapacity(reference.records.filter((record) => (record.overtime ?? 'none') === overtime)),
    })),
  })), [referenceOrders])
  const [machineCount, setMachineCount] = useState(storedDraft?.machineCount || capacityHistory.defaultMachineCount)
  const historyBasis = JSON.stringify([capacityScope, historyFrom, historyTo, ...selectedReferences.map((reference) => reference.key)])
  const previousCapacityBasis = useRef(historyBasis)
  useEffect(() => {
    if (historyBasis === previousCapacityBasis.current) return
    previousCapacityBasis.current = historyBasis
    setMachineCount(capacityHistory.defaultMachineCount)
  }, [historyBasis, capacityHistory.defaultMachineCount])
  useEffect(() => {
    saveForecastDraft(draftCode, { capacityScope, overtimeScope, historyFrom, historyTo, startDate, machineCount, referenceOrderKeys })
  }, [draftCode, capacityScope, overtimeScope, historyFrom, historyTo, startDate, machineCount, referenceOrderKeys])

  const remainingQuantity = Math.max(orderQuantity - totalCompletedQuantity, 0)
  const { dailyQuantity: estimatedDailyQuantity, matchingDays } = forecastDailyCapacity(capacityHistory, machineCount)
  const todayDate = todayInTaipei()
  const tomorrow = parseLocalDate(todayDate)
  tomorrow.setDate(tomorrow.getDate() + 1)
  const scheduleStartDate = startDate || localDateValue(tomorrow)
  const forecastResult = useMemo(() => {
    if (estimatedDailyQuantity <= 0) return { requiredWorkDays: 0, estimatedDate: '', availableWorkDays: 0, availableQuantity: 0, canMeetDeadline: null as boolean | null, quantityDifference: null as number | null }
    let pending = remainingQuantity
    let requiredWorkDays = 0
    let estimatedDate = remainingQuantity <= 0 ? todayDate : ''
    // 指定上工日當天即可計入產能；未指定則維持從明天開始排程。
    const cursor = parseLocalDate(scheduleStartDate)
    cursor.setDate(cursor.getDate() - 1)
    for (let guard = 0; pending > 0 && guard < 3660; guard += 1) {
      cursor.setDate(cursor.getDate() + 1)
      if (!isForecastWorkDay(cursor)) continue
      pending -= estimatedDailyQuantity
      requiredWorkDays += 1
      if (pending <= 0) estimatedDate = localDateValue(cursor)
    }
    let availableWorkDays = 0
    if (dueDate && dueDate >= scheduleStartDate) {
      const dueCursor = parseLocalDate(scheduleStartDate)
      dueCursor.setDate(dueCursor.getDate() - 1)
      const due = parseLocalDate(dueDate)
      while (dueCursor < due) {
        dueCursor.setDate(dueCursor.getDate() + 1)
        if (isForecastWorkDay(dueCursor)) availableWorkDays += 1
      }
    }
    const availableQuantity = availableWorkDays * estimatedDailyQuantity
    const canMeetDeadline = dueDate ? remainingQuantity <= availableQuantity : null
    const quantityDifference = dueDate ? Math.round(availableQuantity - remainingQuantity) : null
    return { requiredWorkDays, estimatedDate, availableWorkDays, availableQuantity, canMeetDeadline, quantityDifference }
  }, [remainingQuantity, estimatedDailyQuantity, dueDate, scheduleStartDate, todayDate])
  const historyRangeText = useHistoryRange ? `${formatDate(historyFrom)} ～ ${formatDate(historyTo)}` : '全部歷史日期'
  const overtimeScopeText = forecastOvertimeLabels[overtimeScope]
  const capacityBasisText = matchingDays
    ? `採用實際使用 ${machineCount} 台的 ${matchingDays} 個加工日`
    : `依每台平均產量換算為 ${machineCount} 台`
  const holidayCalendarIncomplete = [scheduleStartDate, dueDate, forecastResult.estimatedDate].some((value) => value && !hasTaiwanHolidayCalendar(value))
  const holidayCalendarYears = `${TAIWAN_HOLIDAY_CALENDAR_YEARS[0]}～${TAIWAN_HOLIDAY_CALENDAR_YEARS[TAIWAN_HOLIDAY_CALENDAR_YEARS.length - 1]}`
  const resultMessage = historyRangeInvalid ? '歷史開始日期不能晚於歷史結束日期'
    : orderQuantity <= 0 ? '請先在訂單管理設定訂單總數量'
    : !machineCount ? '預計使用機台數必須大於 0'
    : !capacityHistory.historyDays || !capacityHistory.averageQuantityPerMachineDay
      ? '目前條件沒有可用的工作日紀錄。請調整歷史範圍或加班條件。'
      : ''
  return <div className="order-forecast">
    <dl className="forecast-order-details">
      <div><dt>訂單總數量</dt><dd>{orderQuantity > 0 ? formatNumber(orderQuantity) : '未設定'}</dd></div>
      <div><dt>已完成量</dt><dd>{formatNumber(totalCompletedQuantity)}</dd></div>
      <div className="forecast-order-remaining"><dt>剩餘量</dt><dd>{orderQuantity > 0 ? formatNumber(remainingQuantity) : '—'}</dd></div>
      <div><dt>交期</dt><dd>{dueDate ? <time dateTime={dueDate}>{formatDate(dueDate)}</time> : '未設定'}</dd></div>
    </dl>
    <section className="forecast-conditions" aria-labelledby="forecast-conditions-title">
      <h2 id="forecast-conditions-title" className="forecast-section-title">預估條件</h2>
      <div className="forecast-capacity-controls">
        <label className="forecast-setting"><span>歷史產能依據</span><select value={capacityScope} onChange={(event) => changeCapacityScope(event.target.value as ForecastCapacityScope)}><option value="all">全部歷史資料</option><option value="range">指定歷史日期區間</option></select></label>
        {useHistoryRange && <div className="forecast-history-range">
          <ForecastDateField label="歷史開始日期" max={historyTo || undefined} value={historyFrom} onChange={setHistoryFrom} />
          <ForecastDateField label="歷史結束日期" min={historyFrom || undefined} value={historyTo} onChange={setHistoryTo} />
        </div>}
        <label className="forecast-setting"><span>加班條件</span><select value={overtimeScope} onChange={(event) => setOvertimeScope(event.target.value as ForecastOvertimeScope)}>
          {Object.entries(forecastOvertimeLabels).map(([value, label]) => <option key={value} value={value}>{label}</option>)}
        </select></label>
        <label className="forecast-setting"><span>預計使用機台數</span><input type="number" inputMode="numeric" pattern="[0-9]*" min="1" step="1" value={machineCount || ''} onChange={(event) => setMachineCount(Math.max(0, Math.trunc(Number(event.target.value))))} /></label>
        <div className="forecast-start-date">
          <ForecastDateField label="上工日期（選填）" value={startDate} onChange={setStartDate} />
          {startDate && <button type="button" className="button forecast-start-date-clear" onClick={() => setStartDate('')}>清除</button>}
        </div>
      </div>
      {(referenceOrders.length > 0 || importControls) && <button className={`forecast-reference-link${desktopOnlyReferences}`} type="button" onClick={() => {
        if (referenceList.current) referenceList.current.open = true
        referenceSummary.current?.focus({ preventScroll: true })
        referenceList.current?.scrollIntoView({ block: 'start' })
      }}><History aria-hidden="true" /><span>同產品歷史訂單</span><small>已選 {selectedReferences.length} 筆</small></button>}
    </section>
    <section className="forecast-results" aria-labelledby="forecast-results-title">
      <h2 id="forecast-results-title" className="forecast-section-title">預估結果</h2>
      {resultMessage ? <p className="forecast-placeholder warning">{resultMessage}</p> : <>
        <div className="forecast-result-primary">
          <div className="forecast-result-date">
            <span>預計完工日期</span>
            <strong>{formatDate(forecastResult.estimatedDate)}</strong>
          </div>
          {dueDate ? <div className={`forecast-deadline-assessment ${forecastResult.canMeetDeadline ? 'can-meet' : 'will-be-late'}`}>
            {forecastResult.canMeetDeadline ? <ShieldCheck aria-hidden="true" /> : <Triangle aria-hidden="true" />}
            <div>
              <strong>{forecastResult.canMeetDeadline ? '預計可達交' : '預計逾期'}</strong>
              <span>{startDate ? '上工日至交期有' : '交期前還有'} {formatNumber(forecastResult.availableWorkDays)} 個工作日 · {forecastResult.canMeetDeadline ? `產能餘裕 ${formatNumber(Math.max(forecastResult.quantityDifference || 0, 0))} 只` : `尚缺 ${formatNumber(Math.abs(Math.min(forecastResult.quantityDifference || 0, 0)))} 只`}</span>
            </div>
          </div> : <div className="forecast-deadline-assessment"><CalendarClock aria-hidden="true" /><strong>交期未設定</strong></div>}
        </div>
        <div className="forecast-grid">
          <div><span>預估日產量</span><strong>{formatNumber(Math.round(estimatedDailyQuantity))} 只／日</strong></div>
          <div><span>所需加工日</span><strong>{formatNumber(forecastResult.requiredWorkDays)} 日</strong></div>
        </div>
        <details className="forecast-history-basis">
          <summary>計算依據<ChevronDown aria-hidden="true" /></summary>
          <dl>
            <div><dt>產能樣本</dt><dd>{capacityHistory.historyDays} 個加工日 · 總產量 {formatNumber(capacityHistory.capacitySampleQuantity)} 只</dd></div>
            <div><dt>歷史範圍</dt><dd>{historyRangeText} · {overtimeScopeText}</dd></div>
            <div><dt>機台產能</dt><dd>{capacityBasisText}</dd></div>
            <div><dt>上工日期</dt><dd>{formatDate(scheduleStartDate)}{!startDate && '（預設明天）'}</dd></div>
            <div><dt>工作日</dt><dd>星期一至星期五，排除國定假日與補假</dd></div>
          </dl>
        </details>
        {holidayCalendarIncomplete && <p className="forecast-placeholder warning">上工日、交期或完工日超出 {holidayCalendarYears} 年官方行事曆，假日可能未完整排除。</p>}
      </>}
    </section>
    {(referenceOrders.length > 0 || importControls) && <details ref={referenceList} className={`forecast-reference-orders${desktopOnlyReferences}`}>
      <summary ref={referenceSummary}>同產品歷史訂單<small>已選 {selectedReferences.length} 筆</small><ChevronDown aria-hidden="true" /></summary>
      <div className="forecast-reference-content">
        {referenceOrders.length > 0 && <small>勾選後，符合條件的紀錄會納入預估。各加班時段的加工日分開統計。</small>}
        {importControls}
        {referenceCapacities.map((reference) => <div className="forecast-reference-order" key={reference.key}>
          <div className="forecast-reference-order-heading">
            <label>
              <input type="checkbox" checked={referenceOrderKeys.includes(reference.key)} onChange={(event) => toggleReferenceOrder(reference.key, event.target.checked)} />
              <span>{reference.code}<small>{reference.imported && 'Excel 匯入 · '}整筆訂單 {formatNumber(reference.orderWorkDays)} 個加工日</small></span>
            </label>
            {reference.imported && removeImportedOrder && <button type="button" className="button forecast-reference-remove"
              aria-label={`移除 ${reference.code} 的 Excel 參考資料`} disabled={importingWorkbook} onClick={async () => {
                if (await removeImportedOrder(reference)) {
                  toggleReferenceOrder(reference.key, false)
                  referenceSummary.current?.focus({ preventScroll: true })
                }
              }}>移除</button>}
          </div>
          <dl className="forecast-reference-capacities">
            {reference.capacities.map(({ overtime, history }) => <div key={overtime}>
              <dt>{PRODUCTION_OVERTIME[overtime]}</dt>
              <dd>{history.historyDays === 0 ? '無資料' : <>
                <strong>{formatNumber(Math.round(history.capacitySampleQuantity / history.historyDays))} 只／日</strong>
                <small>{history.historyDays} 個加工日 · {history.machineCount} 台機台</small>
              </>}</dd>
            </div>)}
          </dl>
        </div>)}
      </div>
    </details>}
  </div>
}

type OrderSettings = Pick<ProductionOption, 'order_quantity' | 'due_date' | 'order_locked'>
type OrderSettingsDraft = { quantity: string; dueDate: string }
const emptyOrderSettings = { quantity: '', dueDate: '' }

function readOrderSettings(draft: OrderSettingsDraft): OrderSettings {
  const quantity = draft.quantity ? Number(draft.quantity) : null
  if (quantity !== null && (!Number.isInteger(quantity) || quantity < 1 || quantity > 2147483647)) {
    throw new Error('訂單數量須為 1 至 2,147,483,647 的整數')
  }
  return { order_quantity: quantity, due_date: draft.dueDate || null }
}

function ProductionOrderFields({ productInput, draft, setDraft }: { productInput: ReactNode; draft: OrderSettingsDraft; setDraft: (value: OrderSettingsDraft) => void }) {
  const dueDateId = useId()
  return <div className="production-order-fields">
    <Field label="產品編號">{productInput}</Field>
    <Field label="訂單數量"><input type="number" inputMode="numeric" min="1" max="2147483647" step="1" value={draft.quantity} onChange={(event) => setDraft({ ...draft, quantity: event.target.value })} /></Field>
    <div className="field">
      <span><label htmlFor={dueDateId}>交期</label></span>
      <div className="production-order-due-date">
        <input id={dueDateId} type="date" value={draft.dueDate} onChange={(event) => setDraft({ ...draft, dueDate: event.target.value })} />
        {draft.dueDate && <button type="button" className="production-order-due-date-clear" aria-label="清空交期" title="清空交期"
          onClick={() => setDraft({ ...draft, dueDate: '' })}><X size={16} aria-hidden="true" /></button>}
      </div>
    </div>
  </div>
}

function productionOrderDropGap(list: HTMLElement, y: number) {
  const rows = Array.from(list.children)
  const gap = rows.findIndex((row) => {
    const { top, height } = row.getBoundingClientRect()
    return y < top + height / 2
  })
  return gap < 0 ? rows.length : gap
}

function ProductionOptionModal({ type, values, orders, machines, close, save, remove, updateOrder, changeOrderLock, saveOrderSequence, onMachineSaved }: { type: ProductionOptionType; values: string[]; orders: ProductionOption[]; machines: ProductionOption[]; close: () => void; save: (value: string, settings?: OrderSettings) => Promise<void>; remove: (value: string) => Promise<void>; updateOrder?: (currentValue: string, nextValue: string, settings: OrderSettings) => Promise<void>; changeOrderLock: (id: string, locked: boolean) => Promise<void>; saveOrderSequence: (ids: string[]) => Promise<void>; onMachineSaved: () => Promise<void> }) {
  const [value, setValue] = useState('')
  const [error, setError] = useState('')
  const [saving, setSaving] = useState(false)
  const [removing, setRemoving] = useState('')
  const [editing, setEditing] = useState('')
  const [editValue, setEditValue] = useState('')
  const [newSettings, setNewSettings] = useState<OrderSettingsDraft>(emptyOrderSettings)
  const [newOrderLocked, setNewOrderLocked] = useState(false)
  const [changingLock, setChangingLock] = useState('')
  const [editSettings, setEditSettings] = useState<OrderSettingsDraft>(emptyOrderSettings)
  const [updating, setUpdating] = useState(false)
  const [savingSequence, setSavingSequence] = useState(false)
  const [draggedOrder, setDraggedOrder] = useState('')
  const [dropGap, setDropGap] = useState<number | null>(null)
  const orderList = useRef<HTMLDivElement>(null)
  const orderDrag = useRef<{ item: string; pointerId: number; startY: number; y: number; moved: boolean; scrollBox: HTMLElement } | null>(null)
  const [machineView, setMachineView] = useState<{ id: string; mode: 'profile' | 'service' } | null>(null)
  const selectedMachine = machines.find((machine) => machine.id === machineView?.id)
  const label = type === 'product' ? '訂單' : '機台'
  const sorting = Boolean(draggedOrder) || savingSequence
  const orderControlsBusy = saving || Boolean(removing) || updating || Boolean(editing) || Boolean(changingLock)

  useEffect(() => {
    if (!draggedOrder) return
    let frame: number
    const scrollWhileDragging = () => {
      const drag = orderDrag.current
      const list = orderList.current
      if (!drag || !list) return
      const { top, bottom } = drag.scrollBox.getBoundingClientRect()
      // 把手靠近清單或手機整個視窗的上下緣時捲動，讓較遠的訂單也能移到。
      const step = drag.y < top + 36 ? -7 : drag.y > bottom - 36 ? 7 : 0
      const lastScroll = drag.scrollBox.scrollTop
      if (step) drag.scrollBox.scrollTop += step
      if (drag.scrollBox.scrollTop !== lastScroll) setDropGap(productionOrderDropGap(list, drag.y))
      frame = requestAnimationFrame(scrollWhileDragging)
    }
    frame = requestAnimationFrame(scrollWhileDragging)
    return () => cancelAnimationFrame(frame)
  }, [draggedOrder])

  const moveOrder = async (item: string, gap: number) => {
    const from = values.indexOf(item)
    if (savingSequence || from < 0 || gap < 0 || gap > values.length || gap === from || gap === from + 1) return
    const sequence = [...values]
    sequence.splice(from, 1)
    sequence.splice(gap > from ? gap - 1 : gap, 0, item)
    const idsByCode = new Map(orders.map((order) => [order.value, order.id]))
    const ids = sequence.map((code) => idsByCode.get(code) ?? '')
    if (ids.includes('')) { setError('訂單清單已變更，請重新開啟後再排序'); return }
    setError(''); setSavingSequence(true)
    try { await saveOrderSequence(ids) }
    catch (sortError) { setError(messageFor(sortError)) }
    finally { setSavingSequence(false) }
  }

  const startOrderDrag = (event: ReactPointerEvent<HTMLButtonElement>, item: string) => {
    const list = orderList.current
    if (event.button !== 0 || !event.isPrimary || !list || orderDrag.current) return
    const scrollBox = list.scrollHeight > list.clientHeight ? list : list.closest<HTMLElement>('.modal') ?? list
    event.currentTarget.setPointerCapture(event.pointerId)
    orderDrag.current = { item, pointerId: event.pointerId, startY: event.clientY, y: event.clientY, moved: false, scrollBox }
  }

  const updateOrderDrag = (event: ReactPointerEvent<HTMLDivElement>) => {
    const drag = orderDrag.current
    if (drag?.pointerId !== event.pointerId) return
    drag.y = event.clientY
    if (!drag.moved) {
      if (Math.abs(drag.startY - drag.y) < 5) return
      drag.moved = true
      setDraggedOrder(drag.item)
    }
    setDropGap(productionOrderDropGap(event.currentTarget, drag.y))
  }

  const finishOrderDrag = (event: ReactPointerEvent<HTMLDivElement>) => {
    const drag = orderDrag.current
    if (drag?.pointerId !== event.pointerId) return
    orderDrag.current = null
    setDraggedOrder('')
    setDropGap(null)
    if (drag.moved && event.type === 'pointerup') void moveOrder(drag.item, productionOrderDropGap(event.currentTarget, event.clientY))
  }

  const moveOrderByKey = (event: ReactKeyboardEvent<HTMLButtonElement>, item: string, index: number) => {
    if (event.key !== 'ArrowUp' && event.key !== 'ArrowDown') return
    event.preventDefault()
    void moveOrder(item, event.key === 'ArrowUp' ? index - 1 : index + 2)
  }

  const submit = async (event: FormEvent) => {
    event.preventDefault(); setError('')
    if (changingLock || sorting) return
    if (!value.trim()) { setError(type === 'product' ? '請輸入產品編號' : '請輸入機台'); return }
    setSaving(true)
    try {
      const settings = type === 'product' ? readOrderSettings(newSettings) : undefined
      if (settings && newOrderLocked) settings.order_locked = true
      await save(value, settings)
      setValue('')
      setNewSettings(emptyOrderSettings)
      setNewOrderLocked(false)
    } catch (submitError) { setError(messageFor(submitError)) }
    finally { setSaving(false) }
  }
  const removeValue = async (target: string) => {
    setError(''); setRemoving(target)
    try { await remove(target) } catch (removeError) { setError(messageFor(removeError)) }
    finally { setRemoving('') }
  }
  const updateValue = async () => {
    if (!updateOrder || !editing || updating) return
    const normalized = editValue.trim().toUpperCase()
    setError('')
    if (!normalized) { setError('產品編號不能空白'); return }
    setUpdating(true)
    try { await updateOrder(editing, normalized, readOrderSettings(editSettings)); setEditing(''); setEditValue('') }
    catch (updateError) { setError(messageFor(updateError)) }
    finally { setUpdating(false) }
  }
  const toggleOrderLock = async (order: ProductionOption) => {
    setError('')
    setChangingLock(order.id)
    try { await changeOrderLock(order.id, !order.order_locked) }
    catch (lockError) { setError(messageFor(lockError)) }
    finally { setChangingLock('') }
  }
  if (type === 'machine' && machineView && selectedMachine) {
    const back = () => setMachineView(null)
    return machineView.mode === 'profile'
      ? <MachineProfileModal key={selectedMachine.id} machine={selectedMachine} back={back} onSaved={onMachineSaved} />
      : <MachineServiceModal key={selectedMachine.id} machine={selectedMachine} back={back} />
  }
  return <Modal title={type === 'product' ? '訂單管理' : '機台管理'} size={type === 'product' ? 'production-order-modal' : undefined} close={close}>
    <form onSubmit={submit} onKeyDown={preventInputEnterSubmit}>
      {type === 'product' ? <ProductionOrderFields
        productInput={<input value={value} onChange={(event) => setValue(event.target.value)} placeholder="產品編號<訂單編號>" />}
        draft={newSettings} setDraft={setNewSettings}
      /> : <Field label={label} wide><input value={value} onChange={(event) => setValue(event.target.value)} placeholder="例如 MT04" /></Field>}
      {type === 'product' && <label className="production-order-lock-field"><input type="checkbox" checked={newOrderLocked} onChange={(event) => setNewOrderLocked(event.target.checked)} />鎖定訂單</label>}
      <p className="option-help">{type === 'product' ? '鎖定的訂單會從加工登記與查詢的產品選單隱藏。訂單數量與交期可稍後補填。更改產品編號會同步更新既有加工紀錄。' : '更改機台編號會同步更新既有加工紀錄。已有保養維修紀錄的機台無法刪除。'}</p>
      {error && <div className="form-error">{error}</div>}
      <button className="button primary option-add-button" disabled={saving || !!removing || updating || !!changingLock || sorting} type="submit"><Plus />{saving ? '新增中…' : `新增${label}`}</button>
    </form>
    <div className="option-list-head"><span>目前的{label}</span><small>{savingSequence ? '儲存順序中…' : `${values.length} 筆`}</small></div>
    <div className="option-list" ref={orderList} onPointerMove={updateOrderDrag} onPointerUp={finishOrderDrag} onPointerCancel={finishOrderDrag} onLostPointerCapture={finishOrderDrag}>
      {values.length === 0 ? <div className="option-empty">尚未新增任何{label}</div> : values.map((item, index) => {
        const order = type === 'product' ? orders.find((entry) => entry.value === item) : undefined
        const machine = type === 'machine' ? machines.find((entry) => entry.value === item) : undefined
        const lockAction = order?.order_locked ? '解鎖訂單' : '鎖定訂單'
        return <div className={`option-list-item${editing === item ? ' is-editing' : ''}${machine ? ' machine-management-item' : ''}${order && editing !== item ? ' production-order-sort-row' : ''}`} key={item}
          data-order-dragging={draggedOrder === item || undefined}
          data-order-drop={dropGap === index ? 'before' : index === values.length - 1 && dropGap === values.length ? 'after' : undefined}>
        {order && editing !== item && <button type="button" className="production-order-drag-handle" disabled={orderControlsBusy || savingSequence || values.length < 2} onPointerDown={(event) => startOrderDrag(event, item)} onKeyDown={(event) => moveOrderByKey(event, item, index)} aria-label={`調整 ${item} 的順序，可使用上下方向鍵`} title="拖曳排序"><GripVertical /></button>}
        {editing === item
          ? <ProductionOrderFields
            productInput={<input className="option-edit-input" autoFocus value={editValue} onChange={(event) => setEditValue(event.target.value)} onKeyDown={(event) => { if (event.key === 'Enter') { event.preventDefault(); void updateValue() } }} aria-label={`編輯產品編號 ${item}`} />}
            draft={editSettings} setDraft={setEditSettings}
          />
          : <span>{item}{machine?.machine_active === false && <small className="production-order-summary">停用</small>}{order && <small className="production-order-summary">{order.order_locked && <strong className="production-order-lock-status">已鎖定 · </strong>}數量 {order.order_quantity == null ? '未設定' : formatNumber(order.order_quantity)} · 交期 {order.due_date ? formatDate(order.due_date) : '未設定'} · {order.completed_on ? `完工 ${formatDate(order.completed_on)}` : '未完工'}</small>}</span>}
        <div className="option-list-actions">
          {order && editing !== item && <button type="button" className="production-order-lock-button" disabled={orderControlsBusy || sorting} onClick={() => void toggleOrderLock(order)} aria-label={`${lockAction} ${item}`} title={lockAction}>{changingLock === order.id ? '…' : order.order_locked ? <LockKeyholeOpen /> : <LockKeyhole />}</button>}
          {order && (editing === item ? <><button className="option-save-edit" disabled={updating || saving} onClick={() => void updateValue()} aria-label={`儲存訂單 ${item}`} title="儲存修改">{updating ? '…' : <Save />}</button><button disabled={updating} onClick={() => { setEditing(''); setEditValue(''); setError('') }} aria-label="取消編輯" title="取消編輯"><X /></button></> : <button className="option-start-edit" disabled={orderControlsBusy || sorting} onClick={() => { setEditing(item); setEditValue(item); setEditSettings({ quantity: String(order.order_quantity ?? ''), dueDate: order.due_date ?? '' }); setError('') }} aria-label={`編輯訂單 ${item}`} title="編輯訂單"><Pencil /></button>)}
          <button className="danger-icon" disabled={!!removing || updating || !!editing || !!changingLock || sorting} onClick={() => void removeValue(item)} aria-label={`刪除${label} ${item}`} title={`刪除${label}`}>{removing === item ? '…' : <Trash2 />}</button>
        </div>
        {machine && <div className="machine-management-actions">
          <button type="button" className="machine-management-button" onClick={() => setMachineView({ id: machine.id, mode: 'profile' })}><Pencil />基本資料</button>
          <button type="button" className="machine-management-button" onClick={() => setMachineView({ id: machine.id, mode: 'service' })}><History />保養維修紀錄</button>
        </div>}
      </div>
      })}
    </div>
  </Modal>
}

function MachineProfileModal({ machine, back, onSaved }: { machine: ProductionOption; back: () => void; onSaved: () => Promise<void> }) {
  const [code, setCode] = useState(machine.value)
  const [profile, setProfile] = useState<MachineProfile | null>(null)
  const [error, setError] = useState('')
  const [saving, setSaving] = useState(false)
  useEffect(() => {
    let current = true
    void loadMachineProfile(machine.id).then(
      (data) => { if (current) setProfile(data) },
      (failure) => { if (current) setError(messageFor(failure)) },
    )
    return () => { current = false }
  }, [machine.id])

  const submit = async (event: FormEvent) => {
    event.preventDefault()
    if (!profile || saving) return
    setSaving(true); setError('')
    try {
      await saveMachineProfile(machine, code, machine.machine_active !== false, profile)
      await onSaved()
      back()
    } catch (failure) { setError(messageFor(failure)) }
    finally { setSaving(false) }
  }
  return <Modal title={`${machine.value} 基本資料`} close={back} size="machine-management-detail">
    {error && <p className="form-error" role="alert">{error}</p>}
    {!profile && !error && <PageSkeleton />}
    {profile && <form onSubmit={submit} onKeyDown={preventInputEnterSubmit}>
      <div className="production-order-fields">
        <Field label="機台編號"><input required value={code} onChange={(event) => setCode(event.target.value)} /></Field>
        <Field label="機台名稱"><input value={profile.name} onChange={(event) => setProfile({ ...profile, name: event.target.value })} /></Field>
        <Field label="廠牌"><input value={profile.brand} onChange={(event) => setProfile({ ...profile, brand: event.target.value })} /></Field>
        <Field label="型號"><input value={profile.model} onChange={(event) => setProfile({ ...profile, model: event.target.value })} /></Field>
        <Field label="出廠序號"><input value={profile.serial_number} onChange={(event) => setProfile({ ...profile, serial_number: event.target.value })} /></Field>
        <Field label="入廠日期"><input type="date" value={profile.purchased_on ?? ''} onChange={(event) => setProfile({ ...profile, purchased_on: event.target.value || null })} /></Field>
        <Field label="備註"><textarea rows={2} value={profile.notes} onChange={(event) => setProfile({ ...profile, notes: event.target.value })} /></Field>
      </div>
      <div className="modal-tool-actions">
        <button className="button" type="button" disabled={saving} onClick={back}>返回機台管理</button>
        <button className="button primary" type="submit" disabled={saving}><Save />{saving ? '儲存中…' : '儲存基本資料'}</button>
      </div>
    </form>}
  </Modal>
}

type MachineServiceDraft = Omit<MachineServiceInput, 'technician' | 'cost' | 'downtime_minutes'> & {
  technicianType: '' | 'self' | 'vendor'
  vendorName: string
  cost: string
  downtimeHours: string
  recordId: string | null
}

const selfServiceTechnician = '自行處理'
const serviceVendorPrefix = '廠商：'
const machineServiceHours = (minutes: number) => Number((minutes / 60).toFixed(2))
const machineServiceVendorName = (technician: string) =>
  technician.startsWith(serviceVendorPrefix) && technician.length > serviceVendorPrefix.length
    ? technician.slice(serviceVendorPrefix.length)
    : technician

function MachineServiceModal({ machine, back }: { machine: ProductionOption; back: () => void }) {
  const [records, setRecords] = useState<MachineServiceRecord[] | null>(null)
  const [draft, setDraft] = useState<MachineServiceDraft | null>(null)
  const [error, setError] = useState('')
  const [saving, setSaving] = useState(false)
  useEffect(() => {
    let current = true
    void loadMachineServiceRecords(machine.id).then(
      (data) => { if (current) setRecords(data) },
      (failure) => { if (current) setError(messageFor(failure)) },
    )
    return () => { current = false }
  }, [machine.id])

  const submit = async (event: FormEvent) => {
    event.preventDefault()
    if (!draft || saving) return
    setError('')
    const { recordId, technicianType, vendorName, downtimeHours, ...fields } = draft
    const description = fields.description.trim()
    if (!description) { setError('請輸入處理內容'); return }
    if (!fields.service_date || fields.service_date > todayInTaipei()) { setError('請輸入不晚於今天的日期'); return }
    const vendor = vendorName.trim()
    if (technicianType === 'vendor' && !vendor) { setError('請輸入廠商名稱'); return }
    let technician = ''
    if (technicianType === 'self') technician = selfServiceTechnician
    if (technicianType === 'vendor') {
      const previous = records?.find((record) => record.id === recordId)?.technician
      // 編輯其他欄位時，沿用舊紀錄原本的維修人員文字。
      technician = previous && previous !== selfServiceTechnician && machineServiceVendorName(previous) === vendor
        ? previous
        : serviceVendorPrefix + vendor
    }
    setSaving(true)
    try {
      const saved = await saveMachineServiceRecord(machine.id, {
        ...fields, description, technician, cost: fields.cost === '' ? null : Number(fields.cost),
        downtime_minutes: downtimeHours === '' ? null : Math.round(Number(downtimeHours) * 60),
      }, recordId)
      setRecords((current) => [...(current ?? []).filter((record) => record.id !== saved.id), saved]
        .sort((a, b) => b.service_date.localeCompare(a.service_date) || b.created_at.localeCompare(a.created_at) || b.id.localeCompare(a.id)))
      setDraft(null)
    } catch (failure) { setError(messageFor(failure)) }
    finally { setSaving(false) }
  }
  return <Modal title={`${machine.value} 保養維修紀錄`} close={back} size="machine-management-detail">
    {error && <p className="form-error" role="alert">{error}</p>}
    {!records && !error && <PageSkeleton />}
    {draft ? <form onSubmit={submit} onKeyDown={preventInputEnterSubmit}>
      <div className="production-order-fields">
        <Field label="日期"><input required type="date" max={todayInTaipei()} value={draft.service_date} onChange={(event) => setDraft({ ...draft, service_date: event.target.value })} /></Field>
        <Field label="類型"><select value={draft.service_type} onChange={(event) => setDraft({ ...draft, service_type: event.target.value as MachineServiceInput['service_type'] })}><option value="maintenance">保養</option><option value="repair">維修</option></select></Field>
        <Field label="處理內容"><textarea required rows={3} value={draft.description} onChange={(event) => setDraft({ ...draft, description: event.target.value })} /></Field>
        <div className="field">
          <span>維修人員</span>
          <div className="machine-service-technicians" role="group" aria-label="維修人員">
            <label><input type="checkbox" checked={draft.technicianType === 'self'} onChange={(event) => setDraft({ ...draft, technicianType: event.target.checked ? 'self' : '' })} />自行處理</label>
            <label><input type="checkbox" checked={draft.technicianType === 'vendor'} onChange={(event) => setDraft({ ...draft, technicianType: event.target.checked ? 'vendor' : '' })} />廠商</label>
          </div>
        </div>
        {draft.technicianType === 'vendor' && <Field label="廠商名稱"><input required value={draft.vendorName} onChange={(event) => setDraft({ ...draft, vendorName: event.target.value })} /></Field>}
        <Field label="費用"><input type="number" inputMode="decimal" min="0" max="999999999999.99" step="0.01" value={draft.cost} onChange={(event) => setDraft({ ...draft, cost: event.target.value })} /></Field>
        <Field label="停機時數"><input type="number" inputMode="decimal" min="0" step="any" placeholder="小時" value={draft.downtimeHours} onChange={(event) => setDraft({ ...draft, downtimeHours: event.target.value })} /></Field>
      </div>
      <div className="modal-tool-actions">
        <button className="button" type="button" disabled={saving} onClick={() => { setDraft(null); setError('') }}>取消</button>
        <button className="button primary" type="submit" disabled={saving}><Save />{saving ? '儲存中…' : '儲存紀錄'}</button>
      </div>
    </form> : records && <>
      <div className="option-list">
        {!records.length && <div className="option-empty">尚無保養維修紀錄</div>}
        {records.map((record) => <div key={record.id} className="option-list-item machine-service-record">
          <div>
            <strong>{formatDate(record.service_date)} · {record.service_type === 'maintenance' ? '保養' : '維修'}</strong>
            <p>{record.description}</p>
            {(record.technician || record.cost !== null || record.downtime_minutes !== null) && <small className="production-order-summary">{[
              record.technician, record.cost === null ? '' : `費用 ${formatNumber(record.cost)}`,
              record.downtime_minutes === null ? '' : `停機 ${formatNumber(machineServiceHours(record.downtime_minutes))} 小時`,
            ].filter(Boolean).join(' · ')}</small>}
          </div>
          <button type="button" aria-label={`編輯 ${record.service_date} 的紀錄`} title="編輯紀錄" onClick={() => {
            setError('')
            const { id: recordId, service_date, service_type, description, technician, cost, downtime_minutes } = record
            const technicianType = technician === selfServiceTechnician ? 'self' : technician ? 'vendor' : ''
            const vendorName = technicianType === 'vendor' ? machineServiceVendorName(technician) : ''
            setDraft({ recordId, service_date, service_type, description, technicianType, vendorName,
              cost: String(cost ?? ''), downtimeHours: downtime_minutes === null ? '' : String(machineServiceHours(downtime_minutes)) })
          }}><Pencil /></button>
        </div>)}
      </div>
      <div className="modal-tool-actions">
        <button className="button" type="button" onClick={back}>返回機台管理</button>
        <button className="button primary" type="button" onClick={() => {
          setError('')
          setDraft({ recordId: null, service_date: todayInTaipei(), service_type: 'maintenance', description: '', technicianType: '', vendorName: '', cost: '', downtimeHours: '' })
        }}><Plus />新增紀錄</button>
      </div>
    </>}
  </Modal>
}

function FunctionCard({ icon, title, description, tone, onClick, disabled = false, disabledLabel = '即將推出' }: { icon: ReactNode; title: string; description: string; tone: string; onClick?: () => void; disabled?: boolean; disabledLabel?: string }) {
  return <button type="button" className={`function-card ${tone} ${disabled && disabledLabel ? 'is-future' : ''}`} onClick={onClick} disabled={disabled}><span className="function-icon">{icon}</span><span className="function-copy"><strong>{title}</strong><small>{description}</small></span>{disabled ? (disabledLabel && <em>{disabledLabel}</em>) : <ChevronDown className="function-arrow"/>}</button>
}

function PageTitle({ eyebrow, title, titleId, actions }: { eyebrow: string; title: ReactNode; titleId?: string; actions?: ReactNode }) {
  return <div className="page-title"><div><span>{eyebrow}</span><h1 id={titleId}>{title}</h1></div>{actions && <div className="title-actions">{actions}</div>}</div>
}

function StockButtons({ openStock }: { openStock: (type: MovementType) => void }) {
  return <><button className="button inbound" onClick={() => openStock('in')}><ArrowDownToLine />入庫</button><button className="button outbound" onClick={() => openStock('out')}><ArrowUpFromLine />出庫</button></>
}

function ScanButton({ openScanner }: { openScanner: () => void }) {
  return <button className="button scan-button" type="button" onClick={openScanner} aria-label="掃描條碼" title="掃描條碼"><ScanBarcode />掃描條碼</button>
}

function Dashboard({ products, movements, loading, openStock, openScanner, readOnly }: { products: Product[]; movements: Movement[]; loading: boolean; openStock: (t: MovementType) => void; openScanner: () => void; readOnly: boolean }) {
  const month = today().slice(0, 7)
  const inbound = movements.filter((m) => m.movement_type === 'in' && m.movement_date.startsWith(month))
  const outbound = movements.filter((m) => m.movement_type === 'out' && m.movement_date.startsWith(month))
  const stock = products.reduce((sum, p) => sum + p.stock_quantity, 0)
  const value = products.reduce((sum, p) => sum + p.stock_quantity * p.unit_price, 0)
  const inboundQty = inbound.reduce((sum, m) => sum + m.quantity, 0)
  const outboundQty = outbound.reduce((sum, m) => sum + m.quantity, 0)
  const purchased = inbound.reduce((sum, m) => sum + m.quantity * (m.unit_price || 0), 0)

  return <section className="page-content">
    <PageTitle eyebrow={formatDate(today())} title="庫存總覽" actions={!readOnly ? <><ScanButton openScanner={openScanner}/><StockButtons openStock={openStock} /></> : undefined} />
    {loading ? <PageSkeleton /> : <>
      <div className="stats-grid">
        <StatCard label="庫存總數" value={formatNumber(stock)} note={`${products.length} 項刀具`} />
        <StatCard label="庫存價值" value={`$${formatMoney(value)}`} note="以最新單價計算" tone="yellow" />
        <StatCard label="本月入庫" value={formatNumber(inboundQty)} note={`採購 $${formatMoney(purchased)}`} tone="green" />
        <StatCard label="本月出庫" value={formatNumber(outboundQty)} note={outboundQty ? `${outbound.length} 筆領用紀錄` : '本月尚無出庫'} tone="red" />
      </div>
      <MovementChart movements={movements} />
    </>}
  </section>
}

function StatCard({ label, value, note, tone = '' }: { label: string; value: string; note: string; tone?: string }) {
  return <article className={`stat-card ${tone}`}><span>{label}</span><strong>{value}</strong><small>{note}</small></article>
}

function MovementChart({ movements }: { movements: Movement[] }) {
  const days = useMemo(() => {
    const result = Array.from({ length: 14 }, (_, index) => {
      const date = new Date(`${today()}T12:00:00`); date.setDate(date.getDate() - (13 - index))
      const key = date.toISOString().slice(0, 10)
      return { key, label: `${date.getMonth() + 1}/${date.getDate()}`, in: 0, out: 0 }
    })
    movements.forEach((m) => { const item = result.find((d) => d.key === m.movement_date); if (item) item[m.movement_type] += m.quantity })
    return result
  }, [movements])
  const max = Math.max(10, ...days.flatMap((d) => [d.in, d.out]))
  const roundedMax = Math.ceil(max / 100) * 100 || 100
  return <article className="chart-card">
    <div className="chart-head"><span>近 14 天出入庫</span><div className="legend"><i className="green-dot" />入庫<i className="red-dot" />出庫</div></div>
    <div className="chart-wrap">
      <svg viewBox="0 0 760 255" role="img" aria-label="近十四天入庫與出庫數量長條圖">
        {[0, 1, 2, 3, 4].map((i) => { const y = 20 + i * 44; const value = Math.round(roundedMax * (1 - i / 4)); return <g key={i}><line x1="45" x2="744" y1={y} y2={y} /><text x="36" y={y + 5} textAnchor="end">{value}</text></g> })}
        {days.map((day, index) => {
          const x = 52 + index * 49.4; const inH = day.in / roundedMax * 176; const outH = day.out / roundedMax * 176
          return <g key={day.key}><rect className="bar-in" x={x} y={196 - inH} width="14" height={inH} rx="2"/><rect className="bar-out" x={x + 16} y={196 - outH} width="14" height={outH} rx="2"/><text x={x + 15} y="221" textAnchor="middle">{day.label}</text></g>
        })}
      </svg>
    </div>
  </article>
}

// 庫存管理的品名搜尋可省略連字號，條碼與其他欄位沿用原本的比對方式。
function matchesProductName(name: string | undefined, query: string) {
  const withoutHyphens = query.replaceAll('-', '')
  return Boolean(withoutHyphens && name?.toLowerCase().replaceAll('-', '').includes(withoutHyphens))
}

// 庫存三頁的搜尋框要求同一筆資料符合每個關鍵字，關鍵字可分別命中不同欄位。
function inventorySearch(query: string) {
  const keywords = query.trim().toLowerCase().split(/\s+/).filter(Boolean)
  return (fields: string, productName: string | undefined) =>
    keywords.every((keyword) => fields.includes(keyword) || matchesProductName(productName, keyword))
}

const inventorySearchPlaceholder = '掃描條碼或搜尋（關鍵字用空格分隔）'

function MovementsPage({ products, movements, loading, openStock, openScanner, readOnly, onDelete }: { products: Product[]; movements: Movement[]; loading: boolean; openStock: (t: MovementType) => void; openScanner: () => void; readOnly: boolean; onDelete: (movement: Movement) => void }) {
  const [query, setQuery] = useState('')
  const [type, setType] = useState<'all' | MovementType>('all')
  const [from, setFrom] = useState('')
  const [to, setTo] = useState('')
  const productsById = useMemo(() => new Map(products.map((product) => [product.id, product])), [products])
  // 出入庫的搜尋內容只在紀錄或刀具清單更新時整理，輸入關鍵字時沿用。
  const searchRows = useMemo(() => movements.map((movement) => {
    const product = productsById.get(movement.product_id) ?? movement.product
    const fields = `${product?.barcode || ''} ${product?.code || ''} ${product?.name || ''} ${product?.brand || ''} ${movement.supplier || ''} ${movement.notes || ''} ${isInitialStockNote(movement.notes) ? INITIAL_STOCK_NOTE : ''}`.toLowerCase()
    return { movement, fields, productName: product?.name }
  }), [movements, productsById])
  const { filtered, inQty, outQty, purchased } = useMemo(() => {
    const matches = inventorySearch(query)
    const filtered: Movement[] = []
    let inQty = 0
    let outQty = 0
    let purchased = 0
    for (const { movement, fields, productName } of searchRows) {
      if ((type !== 'all' && movement.movement_type !== type) || (from && movement.movement_date < from)
        || (to && movement.movement_date > to) || !matches(fields, productName)) continue
      filtered.push(movement)
      if (movement.movement_type === 'in') {
        inQty += movement.quantity
        purchased += movement.quantity * (movement.unit_price || 0)
      } else outQty += movement.quantity
    }
    return { filtered, inQty, outQty, purchased }
  }, [searchRows, query, type, from, to])
  return <section className="page-content">
    <PageTitle eyebrow="STOCK MOVEMENTS" title="出入庫" actions={!readOnly ? <><ScanButton openScanner={openScanner}/><StockButtons openStock={openStock} /></> : undefined} />
    <div className="filter-card">
      <SearchField value={query} setValue={setQuery} placeholder={inventorySearchPlaceholder} scanProducts={products} />
      <div className="filter-row">
        <label className="select-wrap"><select value={type} onChange={(e) => setType(e.target.value as 'all' | MovementType)}><option value="all">全部類型</option><option value="in">入庫</option><option value="out">出庫</option></select><ChevronDown /></label>
        <label className="date-wrap"><input type="date" value={from} onChange={(e) => setFrom(e.target.value)} aria-label="開始日期"/><CalendarDays /></label>
        <label className="date-wrap"><input type="date" value={to} onChange={(e) => setTo(e.target.value)} aria-label="結束日期"/><CalendarDays /></label>
      </div>
    </div>
    <div className="movement-summary"><span>{filtered.length} 筆</span><b className="green-text">入 +{formatNumber(inQty)}</b><b className="red-text">出 -{formatNumber(outQty)}</b><b className="yellow-text">採購 ${formatMoney(purchased)}</b></div>
    {loading ? <PageSkeleton /> : <MovementTable movements={filtered} productsById={productsById} readOnly={readOnly} onDelete={onDelete} />}
  </section>
}

function MovementTable({ movements, productsById, readOnly, onDelete }: { movements: Movement[]; productsById: Map<string, Product>; readOnly: boolean; onDelete: (movement: Movement) => void }) {
  return <div className="table-card"><table className={`data-table movement-table ${readOnly ? 'guest-read-only-table' : ''}`}><thead><tr><th>類型</th><th>日期</th><th>編號</th><th>品名</th><th className="number">數量</th><th className="number">單價</th><th className="number">金額</th><th>供應商</th><th>備註</th>{!readOnly && <th aria-label="操作" />}</tr></thead><tbody>
    {movements.length === 0 ? <EmptyRow colSpan={readOnly ? 9 : 10} label="沒有符合條件的出入庫紀錄" /> : movements.map((m) => {
      const p = m.product ?? productsById.get(m.product_id)
      const initialStock = isInitialStockNote(m.notes)
      return <tr key={m.id}><td><span className={`tag ${m.movement_type}`}>{m.movement_type === 'in' ? '入庫' : '出庫'}</span></td><td className="muted nowrap">{formatDate(m.movement_date)}</td><td className="code">{p?.code}</td><td className="product-name">{p?.name}</td><td className={`number ${m.movement_type === 'in' ? 'green-text' : 'red-text'}`}>{m.movement_type === 'in' ? '+' : '-'}{formatNumber(m.quantity)} <small>{p?.unit}</small></td><td className="number">{m.unit_price ? formatMoney(m.unit_price) : '—'}</td><td className="number muted">{m.unit_price ? formatMoney(m.quantity * m.unit_price) : '—'}</td><td>{m.supplier || '—'}</td>
        <td className="muted note-cell"><span>{initialStock ? INITIAL_STOCK_NOTE : m.notes || '—'}{initialStock && <small className="movement-record-time">{formatTaipeiRecordTime(m.created_at, true)}</small>}</span></td>
        {!readOnly && <td><div className="row-actions"><button className="danger-icon" onClick={() => onDelete(m)} aria-label={`刪除 ${formatDate(m.movement_date)} ${p?.name || ''} ${m.movement_type === 'in' ? '入庫' : '出庫'}紀錄`} title="刪除紀錄並重算庫存"><Trash2 /></button></div></td>}</tr>
    })}
  </tbody></table></div>
}

const priceEntriesFor = (productId: string, movements: Movement[]) => movements
  .filter((movement) => movement.product_id === productId && movement.movement_type === 'in' && movement.unit_price !== null)
  .sort((a, b) => `${b.movement_date}-${b.created_at}`.localeCompare(`${a.movement_date}-${a.created_at}`))

const isPurchaseEntry = (movement: Movement) => !/^庫存盤點調整[：:]/.test(movement.notes || '')

function parseStocktakeQuantity(value: string) {
  if (!/^[0-9]+$/.test(value.trim())) return null
  const quantity = Number(value)
  return Number.isSafeInteger(quantity) && quantity >= 0 ? quantity : null
}

type StocktakeChange = { product: Product; actual: number }

function StocktakePage({ products, loading, add, openScanner, onSaved }: { products: Product[]; loading: boolean; add: () => void; openScanner: () => void; onSaved: (count: number) => Promise<void> }) {
  const [query, setQuery] = useState('')
  const [category, setCategory] = useState('全部分類')
  const [drafts, setDrafts] = useState<Record<string, string>>({})
  const [noteDrafts, setNoteDrafts] = useState<Record<string, string>>({})
  const [noteProduct, setNoteProduct] = useState<Product | null>(null)
  const [historyProduct, setHistoryProduct] = useState<Product | null>(null)
  const [review, setReview] = useState<{ changes: StocktakeChange[]; batch: boolean } | null>(null)
  const [saving, setSaving] = useState(false)
  const saveInProgress = useRef(false)
  const requests = useRef(new Map<string, { payload: string; key: string }>())
  const [pageError, setPageError] = useState('')
  const categories = ['全部分類', ...PRODUCT_CATEGORIES]
  const matchesSearch = inventorySearch(query)
  /* 「庫存盤點」的「表格資料順序」：依刀具最後更新時間由新到舊排列；時間相同時再依編號由新到舊。 */
  const filtered = products
    .filter((product) => {
      const haystack = `${product.code} ${product.barcode || ''} ${product.name} ${product.brand} ${product.supplier}`.toLowerCase()
      return matchesSearch(haystack, product.name) && (category === '全部分類' || product.category === category)
    })
    .sort((a, b) => b.updated_at.localeCompare(a.updated_at) || b.code.localeCompare(a.code))
  const actualFor = (product: Product) => drafts[product.id] ?? ''
  const differenceFor = (product: Product) => {
    const actual = parseStocktakeQuantity(actualFor(product))
    return actual === null ? null : actual - product.stock_quantity
  }
  const pendingChanges = products.flatMap((product) => {
    const actual = parseStocktakeQuantity(actualFor(product))
    return actual === null || actual === product.stock_quantity ? [] : [{ product, actual }]
  })
  const noPriceCount = filtered.filter((product) => product.unit_price <= 0).length

  const closeUpdate = () => {
    if (saveInProgress.current) return
    setPageError('')
    setReview(null)
  }

  const save = async () => {
    if (!review || saveInProgress.current) return
    saveInProgress.current = true
    setPageError('')
    setSaving(true)
    let saved = 0
    try {
      for (const { product, actual } of review.changes) {
        const notes = noteDrafts[product.id] ?? ''
        const payload = JSON.stringify([actual, notes])
        const previous = requests.current.get(product.id)
        // 連線中斷後重試相同數量與備註，沿用原請求編號，避免重複登記。
        const key = previous?.payload === payload ? previous.key : crypto.randomUUID()
        requests.current.set(product.id, { payload, key })
        try {
          await setStocktakeQuantity({ product_id: product.id, actual_quantity: actual, notes, request_key: key })
        } catch (error) {
          setReview({ ...review, changes: review.changes.slice(saved) })
          setPageError(`${saved ? `已更新 ${formatNumber(saved)} 筆。` : ''}${product.code} 更新失敗：${messageFor(error)}`)
          return
        }
        requests.current.delete(product.id)
        setDrafts((current) => ({ ...current, [product.id]: '' }))
        setNoteDrafts((current) => ({ ...current, [product.id]: '' }))
        saved += 1
      }
      setReview(null)
    } finally {
      try {
        if (saved) await onSaved(saved)
      } finally {
        saveInProgress.current = false
        setSaving(false)
      }
    }
  }

  const keepNote = (event: FormEvent<HTMLFormElement>, product: Product) => {
    event.preventDefault()
    const note = String(new FormData(event.currentTarget).get('note') ?? '').trim()
    setNoteDrafts((current) => ({ ...current, [product.id]: note }))
    setNoteProduct(null)
  }

  return <section className="page-content stocktake-page">
    <PageTitle eyebrow="STOCKTAKE" title="庫存盤點" actions={<><ScanButton openScanner={openScanner}/><button className="button primary" onClick={add}><Plus />新增品項</button></>} />
    <div className="stocktake-summary">
      <div><span>目前顯示</span><strong>{formatNumber(filtered.length)}</strong><small>個品項</small></div>
      <div><span>未設定單價</span><strong>{formatNumber(noPriceCount)}</strong><small>仍可盤點</small></div>
      <div className={pendingChanges.length ? 'attention' : ''}><span>待儲存差異</span><strong>{formatNumber(pendingChanges.length)}</strong><small>個品項</small></div>
    </div>
    {pendingChanges.length > 0 && <div className="stocktake-review-actions">
      <button className="button stocktake-confirm-button" type="button" disabled={saving || loading} onClick={() => setReview({ changes: pendingChanges, batch: true })}><ClipboardCheck/>檢視待儲存差異</button>
    </div>}
    <div className="filter-card product-filter"><SearchField value={query} setValue={setQuery} placeholder={inventorySearchPlaceholder} scanProducts={products}/><label className="select-wrap"><select value={category} onChange={(event) => setCategory(event.target.value)}>{categories.map((value) => <option key={value}>{value}</option>)}</select><ChevronDown /></label></div>
    {loading ? <PageSkeleton /> : <div className="table-card"><table className="data-table stocktake-table"><thead><tr><th>編號</th><th>品名</th><th>分類</th><th>單價</th><th className="number">庫存</th><th className="number">實際數量</th><th aria-label="操作" /></tr></thead><tbody>
      {filtered.length === 0 ? <EmptyRow colSpan={7} label="沒有符合條件的刀具"/> : filtered.map((product) => {
        const difference = differenceFor(product)
        const invalid = actualFor(product) !== '' && difference === null
        const differenceClass = invalid ? 'invalid' : difference !== null && difference > 0 ? 'increase' : difference !== null && difference < 0 ? 'decrease' : ''
        const differenceText = difference === null ? (invalid ? '格式錯誤' : '—') : `${difference > 0 ? '+' : ''}${formatNumber(difference)}`
        return <tr key={product.id} className={difference ? 'has-stocktake-difference' : ''}>
          <td className="code">{product.code}</td>
          <td className="product-name">{product.name}</td>
          <td><span className="tag neutral">{product.category}</span></td>
          <td className="number">{product.unit_price > 0 ? <span className="known-price">{formatMoney(product.unit_price)}</span> : <span className="unknown-price">未設定</span>}</td>
          <td className="number quantity">{formatNumber(product.stock_quantity)} <small>{product.unit}</small></td>
          <td><div className="stocktake-actual">
            <label className={`stocktake-quantity ${invalid ? 'invalid' : ''}`}><input type="text" inputMode="numeric" disabled={saving} value={actualFor(product)} onFocus={(event) => event.currentTarget.select()} onChange={(event) => { setDrafts((current) => ({ ...current, [product.id]: event.target.value })); setPageError('') }} aria-label={`${product.name} 實際盤點數量`}/><span>{product.unit}</span></label>
            <output className={`stocktake-difference ${differenceClass}`} aria-label="盤點差異" title={differenceText}>{differenceText}</output>
          </div></td>
          <td><div className="stocktake-row-actions">
            <button className="stocktake-save" type="button" onClick={() => {
              const actual = parseStocktakeQuantity(actualFor(product))
              if (actual !== null && actual !== product.stock_quantity) setReview({ changes: [{ product, actual }], batch: false })
            }} disabled={saving || difference === null || difference === 0}><Save />更新</button>
            <button className={`button stocktake-note-button ${noteDrafts[product.id] ? 'has-note' : ''}`} type="button" aria-label={`${product.name} 的盤點備註${noteDrafts[product.id] ? '（已填寫）' : ''}`} disabled={saving} onClick={() => setNoteProduct(product)}><Pencil/>備註</button>
            <button className="button stocktake-history-button" type="button" aria-label={`查看 ${product.name} 的歷史資料`} onClick={() => setHistoryProduct(product)}><History/>查看</button>
          </div></td>
        </tr>
      })}
    </tbody></table></div>}
    {review && <Modal title={review.batch ? '待儲存盤點差異' : '確認更新庫存數量'} close={closeUpdate}>
      <StocktakeConfirmation changes={review.changes} batch={review.batch} error={pageError} saving={saving} cancel={closeUpdate} confirm={() => void save()}/>
    </Modal>}
    {noteProduct && <Modal title={`盤點備註 ${noteProduct.code}`} close={() => setNoteProduct(null)}>
      <form onSubmit={(event) => keepNote(event, noteProduct)}>
        <p className="modal-intro">{noteProduct.name}。按「更新」完成盤點時，備註會一併寫入歷史資料。</p>
        <Field label="備註"><textarea name="note" defaultValue={noteDrafts[noteProduct.id] ?? ''} /></Field>
        <div className="modal-tool-actions">
          <button className="button secondary" type="button" onClick={() => setNoteProduct(null)}>取消</button>
          <button className="button primary" type="submit">確定</button>
        </div>
      </form>
    </Modal>}
    {historyProduct && <StocktakeHistoryModal product={historyProduct} close={() => setHistoryProduct(null)}/>}
  </section>
}

function StocktakeConfirmation({ changes, batch = false, error, saving, cancel, confirm }: { changes: StocktakeChange[]; batch?: boolean; error: string; saving: boolean; cancel: () => void; confirm: () => void }) {
  return <>
    {changes.map(({ product, actual }) => {
      const difference = actual - product.stock_quantity
      return <div className="modal-replacement-details" key={product.id}>
        <strong>{product.code} · {product.name}</strong>
        <div className="modal-replacement-original"><strong>目前庫存</strong><br/>{formatNumber(product.stock_quantity)} {product.unit}</div>
        <div className="modal-replacement-incoming"><strong>盤點後庫存</strong><br/>{formatNumber(actual)} {product.unit}</div>
        <strong>盤點差異　{difference > 0 ? '+' : ''}{formatNumber(difference)} {product.unit}</strong>
      </div>
    })}
    {error && <div className="form-error modal-tool-error" role="alert">{error}</div>}
    <div className="modal-tool-actions">
      <button className="button modal-replacement-cancel" type="button" autoFocus disabled={saving} onClick={cancel}>取消</button>
      <button className="button stocktake-confirm-button" type="button" disabled={saving} onClick={confirm}><Save/>{saving ? '儲存中…' : batch ? `確認更新 ${formatNumber(changes.length)} 筆` : '確認更新'}</button>
    </div>
  </>
}

function StocktakeHistoryModal({ product, close }: { product: Product; close: () => void }) {
  const [history, setHistory] = useState<[PromiseSettledResult<Movement[]>, PromiseSettledResult<OperationLogEntry[]>] | null>(null)

  useEffect(() => {
    let cancelled = false
    void Promise.allSettled([loadProductMovements(product.id), loadProductChanges(product.code, product.created_at)]).then((result) => {
      if (!cancelled) setHistory(result)
    })
    return () => { cancelled = true }
  }, [product.id, product.code, product.created_at])

  const [movementHistory, changeHistory] = history || []
  const movements = movementHistory?.status === 'fulfilled'
    ? [...movementHistory.value].sort((a, b) => b.movement_date.localeCompare(a.movement_date) || Date.parse(b.created_at) - Date.parse(a.created_at))
    : []
  const changes = changeHistory?.status === 'fulfilled' ? changeHistory.value : []

  return <Modal title={`歷史資料 ${product.code}`} size="large" close={close}>
    <div className="stocktake-history">
      <section className="stocktake-history-card">
        <h3>{product.name}</h3>
        <p>庫存 {formatNumber(product.stock_quantity)} {product.unit} · 目前單價 {product.unit_price > 0 ? formatMoney(product.unit_price) : '未設定'}</p>
        {product.purchased_at && <p>最近購入日期 {formatDate(product.purchased_at)}{product.supplier && ` · ${product.supplier}`}</p>}
        {product.notes?.trim() && <p className="stocktake-history-note">刀具備註　{product.notes}</p>}
      </section>
      {!history && <p role="status">讀取歷史資料中…</p>}
      {history && <>
        <section>
          <h3>出入庫、購入與盤點紀錄</h3>
          {movementHistory?.status === 'rejected' && <p className="form-error" role="alert">無法讀取庫存歷史。{messageFor(movementHistory.reason)}</p>}
          {movementHistory?.status === 'fulfilled' && !movements.length && <p>目前沒有庫存異動紀錄。</p>}
          {movements.length > 0 && <ul className="stocktake-history-movements">
            {movements.map((movement) => {
              const initial = isInitialStockNote(movement.notes)
              const stocktake = /^庫存盤點調整[：:]/.test(movement.notes || '')
              const inbound = movement.movement_type === 'in'
              const unitPrice = movement.unit_price ?? 0
              const priced = unitPrice > 0
              const label = initial ? INITIAL_STOCK_NOTE : stocktake ? '盤點' : inbound ? (priced ? '入庫／購入' : '入庫') : '出庫'
              return <li className="stocktake-history-card" key={movement.id}>
                <strong>{label} · {formatDate(movement.movement_date)}</strong>
                <time dateTime={movement.created_at}>登記於 {formatTaipeiRecordTime(movement.created_at, true, true)}</time>
                <p>{inbound ? '+' : '−'}{formatNumber(movement.quantity)} {product.unit} · 庫存餘額 {formatNumber(movement.stock_after)} {product.unit}</p>
                {priced && <p>單價 {formatMoney(unitPrice)}{!stocktake && ` · 金額 ${formatMoney(unitPrice * movement.quantity)}`}</p>}
                {movement.supplier && <p>供應商　{movement.supplier}</p>}
                {!initial && movement.notes?.trim() && <p className="stocktake-history-note">備註　{movement.notes}</p>}
              </li>
            })}
          </ul>}
        </section>
        <section>
          <h3>修改與刪除紀錄</h3>
          {changeHistory?.status === 'rejected' && <p className="form-error" role="alert">無法讀取修改紀錄。{messageFor(changeHistory.reason)}</p>}
          {changeHistory?.status === 'fulfilled' && !changes.length && <p>{isTestMode ? '測試模式沒有雲端修改紀錄。' : isDemoMode ? '示範模式沒有雲端修改紀錄。' : '目前沒有這件刀具的修改或刪除紀錄。'}</p>}
          {changes.length > 0 && <ol className="operation-log-list">{changes.map((entry) => <OperationLogItem key={entry.id} entry={entry}/>)}</ol>}
        </section>
      </>}
    </div>
  </Modal>
}

function ProductsPage({ products, movements, loading, add, edit, copy, openStock, openScanner, viewHistory, readOnly, onDelete }: { products: Product[]; movements: Movement[]; loading: boolean; add: () => void; edit: (p: Product) => void; copy: (p: Product) => void; openStock: (type: MovementType, productId: string) => void; openScanner: () => void; viewHistory: (p: Product) => void; readOnly: boolean; onDelete: (p: Product) => void }) {
  const [query, setQuery] = useState('')
  const [category, setCategory] = useState('全部分類')
  const categories = ['全部分類', ...PRODUCT_CATEGORIES]
  const matchesSearch = inventorySearch(query)
  const filtered = products
    .filter((product) => {
      const haystack = `${product.code} ${product.barcode || ''} ${product.name} ${product.brand} ${product.supplier}`.toLowerCase()
      return matchesSearch(haystack, product.name) && (category === '全部分類' || product.category === category)
    })
    .sort((a, b) => {
      const updatedA = Date.parse(a.updated_at) || Date.parse(a.created_at) || 0
      const updatedB = Date.parse(b.updated_at) || Date.parse(b.created_at) || 0
      return updatedB - updatedA
        || (b.purchased_at || '').localeCompare(a.purchased_at || '')
        || b.code.localeCompare(a.code)
    })
  return <section className="page-content">
    <PageTitle eyebrow="TOOLS" title="刀具資料" actions={!readOnly ? <><ScanButton openScanner={openScanner}/><button className="button primary" onClick={add}><Plus />新增品項</button></> : undefined} />
    <div className="filter-card product-filter"><SearchField value={query} setValue={setQuery} placeholder={inventorySearchPlaceholder} scanProducts={products}/><label className="select-wrap"><select value={category} onChange={(e) => setCategory(e.target.value)}>{categories.map((c) => <option key={c}>{c}</option>)}</select><ChevronDown /></label></div>
    {loading ? <PageSkeleton /> : <div className="table-card"><table className="data-table product-table"><thead><tr><th>編號</th><th>品名</th><th>廠牌</th><th>供應商</th><th>分類</th><th className="number">數量</th><th className="number">單價</th><th className="number" aria-label="漲幅" /><th>購入日期</th><th aria-label="操作" /></tr></thead><tbody>
      {filtered.length === 0 ? <EmptyRow colSpan={10} label="沒有符合條件的刀具"/> : filtered.map((p) => {
        const prices = priceEntriesFor(p.id, movements).filter(isPurchaseEntry)
        const latest = prices[0]?.unit_price ?? p.unit_price
        const previous = prices[1]?.unit_price
        const percent = previous ? Math.round(((latest - previous) / previous) * 100) : null
        const percentClass = percent === null || percent === 0 ? 'price-flat' : percent > 0 ? 'price-up' : 'price-down'
        const percentLabel = percent === null ? '—' : percent === 0 ? '0%' : `${percent > 0 ? '▲' : '▼'}${Math.abs(percent)}%`
        const purchaseRecord = prices.find((entry) => entry.movement_date === p.purchased_at)
        const recordedAt = purchaseRecord?.created_at || p.created_at
        return <tr key={p.id}><td className="code">{p.code}</td><td className="product-name">{p.name}{p.barcode && <small className="product-barcode"><ScanBarcode />{p.barcode}</small>}</td><td><strong>{p.brand || '—'}</strong></td><td className="muted"><strong>{p.supplier || '—'}</strong></td><td><span className="tag neutral">{p.category}</span></td><td className="number quantity"><strong>{formatNumber(p.stock_quantity)}</strong> <small>{p.unit}</small></td><td className="number price-cell"><span>{formatMoney(p.unit_price)}</span><span className={`mobile-price-change ${percentClass}`}>{percentLabel}</span></td><td className="number price-change-cell"><span className={percentClass}>{percentLabel}</span></td><td className="muted nowrap"><span className="product-purchase-datetime"><span>{p.purchased_at ? formatDate(p.purchased_at) : '—'}</span><span>{formatTaipeiRecordTime(recordedAt, false, true)}</span></span></td><td><div className={`row-actions product-actions ${readOnly ? 'guest-view-actions' : ''}`}>{!readOnly && <><button className="in-icon" onClick={() => openStock('in', p.id)} aria-label={`${p.name} 入庫`} title="入庫"><ArrowDownToLine /></button><button className="out-icon" onClick={() => openStock('out', p.id)} aria-label={`${p.name} 出庫`} title="出庫"><ArrowUpFromLine /></button></>}<button className="history-icon" onClick={() => viewHistory(p)} aria-label={`${p.name} 歷史價格`} title="歷史價格"><History /></button>{!readOnly && <><button onClick={() => edit(p)} aria-label={`編輯 ${p.name}`} title="編輯"><Pencil /></button><button className="product-copy-button" type="button" onClick={() => copy(p)} aria-label={`以 ${p.name} 新增刀具`} title="以此刀具新增"><Copy /></button><button className="danger-icon" onClick={() => onDelete(p)} aria-label={`刪除 ${p.name}`} title="刪除"><Trash2 /></button></>}</div></td></tr>
      })}
    </tbody></table></div>}
  </section>
}

function SearchField({ value, setValue, placeholder, scanProducts = [] }: { value: string; setValue: (v: string) => void; placeholder: string; scanProducts?: Product[] }) {
  const inputRef = useRef<HTMLInputElement>(null)
  const clearTimerRef = useRef<number | null>(null)
  const [inputValue, setInputValue] = useState(value)
  const [scanResult, setScanResult] = useState<{ success: boolean; message: string } | null>(null)

  useEffect(() => { setInputValue(value) }, [value])
  useEffect(() => () => {
    if (clearTimerRef.current !== null) window.clearTimeout(clearTimerRef.current)
  }, [])

  /* 「出入庫、庫存盤點、刀具資料」的「條碼搜尋」：清空可輸入文字但保留篩選條件，下一筆掃描會直接取代上一筆。 */
  const finishBarcodeScan = (event: ReactKeyboardEvent<HTMLInputElement>) => {
    if (event.key !== 'Enter' || event.nativeEvent.isComposing || !scanProducts.length) return
    event.preventDefault()
    const barcode = inputValue.trim()
    if (!barcode) return
    const matchedProduct = scanProducts.find((product) => product.barcode?.trim().toLowerCase() === barcode.toLowerCase())
    // 多個關鍵字按 Enter 後保留輸入，方便繼續修改。
    if (!matchedProduct && /\s/.test(barcode)) {
      if (clearTimerRef.current !== null) window.clearTimeout(clearTimerRef.current)
      clearTimerRef.current = null
      return
    }
    setScanResult(matchedProduct
      ? { success: true, message: `掃碼成功：${matchedProduct.code} ${matchedProduct.name}` }
      : { success: false, message: `掃碼失敗：找不到條碼 ${barcode}` })
    if (clearTimerRef.current !== null) window.clearTimeout(clearTimerRef.current)
    clearTimerRef.current = window.setTimeout(() => {
      setInputValue('')
      setScanResult(null)
      inputRef.current?.focus()
      clearTimerRef.current = null
    }, 1800)
  }

  const clearSearch = () => {
    if (clearTimerRef.current !== null) window.clearTimeout(clearTimerRef.current)
    clearTimerRef.current = null
    setScanResult(null)
    setInputValue('')
    setValue('')
    inputRef.current?.focus()
  }

  const inputPlaceholder = !inputValue && value ? `目前保留 ${value} 的搜尋結果，可直接掃描下一筆` : placeholder
  return <label className="search-field"><Search /><input ref={inputRef} value={inputValue} onChange={(e) => { setInputValue(e.target.value); setValue(e.target.value); setScanResult(null) }} onKeyDown={finishBarcodeScan} placeholder={inputPlaceholder}/>{(inputValue || value) && <button type="button" onClick={clearSearch} aria-label="清除搜尋文字與目前結果"><X /></button>}{scanResult && <span className={`search-scan-status ${scanResult.success ? 'success' : 'failure'}`} role="status">{scanResult.success ? <ShieldCheck/> : <Triangle/>}<strong>{scanResult.message}</strong><small>輸入文字即將清空，搜尋結果會保留，可繼續掃描下一筆</small></span>}</label>
}

function EmptyRow({ colSpan, label }: { colSpan: number; label: string }) { return <tr><td colSpan={colSpan}><div className="empty-state"><ClipboardList />{label}</div></td></tr> }

function StockModal({ type, initialProductId, products, close, switchType, save }: { type: MovementType; initialProductId?: string; products: Product[]; close: () => void; switchType: (t: MovementType) => void; save: (input: MovementInput) => Promise<void> }) {
  const [productId, setProductId] = useState(initialProductId || '')
  const [quantity, setQuantity] = useState('')
  const quantityInput = useRef<HTMLInputElement>(null)
  const [date, setDate] = useState(today())
  const [price, setPrice] = useState('')
  const [supplier, setSupplier] = useState('')
  const [notes, setNotes] = useState('')
  const [busy, setBusy] = useState(false)
  const [formError, setFormError] = useState('')
  const saveRequest = useRef<{ payload: string; key: string } | null>(null)
  const saving = useRef(false)
  const selected = products.find((p) => p.id === productId)
  const supplierOptions = Array.from(new Set(products.map((product) => product.supplier.trim()).filter(Boolean))).sort((a, b) => a.localeCompare(b, 'zh-Hant'))
  const totalPrice = Number(quantity || 0) * Number(price || 0)
  useEffect(() => { if (selected && type === 'in') { setPrice(String(selected.unit_price || '')); setSupplier(selected.supplier || '') } }, [productId, type])
  const submit = async (e: FormEvent) => {
    e.preventDefault()
    if (saving.current) return
    setFormError('')
    if (!productId || Number(quantity) <= 0) { setFormError('請選擇商品並輸入大於 0 的數量'); return }
    if (type === 'in' && Number(price) < 0) { setFormError('單價不能小於 0'); return }
    const input = { product_id: productId, movement_type: type, quantity: Number(quantity), movement_date: date, unit_price: Number(price) || 0, supplier, notes }
    const payload = JSON.stringify(input)
    const key = saveRequest.current?.payload === payload ? saveRequest.current.key : crypto.randomUUID()
    saveRequest.current = { payload, key }
    saving.current = true
    setBusy(true)
    try { await save({ ...input, request_key: key }) }
    catch (err) {
      setFormError(messageFor(err))
      saving.current = false
      setBusy(false)
    }
  }
  return <Modal close={() => { if (!saving.current) close() }} title={`登記${type === 'in' ? '入庫' : '出庫'}`} size="stock-movement-modal">
    <form className="stock-movement-form" onSubmit={submit} onKeyDown={preventInputEnterSubmit}>
      <div className="segmented"><button type="button" className={type === 'in' ? 'selected-in' : ''} onClick={() => switchType('in')}>入庫</button><button type="button" className={type === 'out' ? 'selected-out' : ''} onClick={() => switchType('out')}>出庫</button></div>
      <Field label="刀具" wide><ProductPicker products={products} value={productId} onChange={(id) => {
        setProductId(id)
        if (id && type === 'out') quantityInput.current?.focus()
      }}/></Field>
      {selected && <div className="stock-hint">目前庫存 <strong>{formatNumber(selected.stock_quantity)} {selected.unit}</strong></div>}
      <div className="form-grid">
        <Field label="數量"><input ref={quantityInput} id="stock-movement-quantity" autoFocus={type === 'out' && Boolean(initialProductId)} required min="1" step="1" type="number" inputMode="numeric" pattern="[0-9]*" value={quantity} onChange={(e) => setQuantity(e.target.value)}/></Field>
        <Field label={type === 'in' ? '購入日期' : '出庫日期'}><input required type="date" value={date} onChange={(e) => setDate(e.target.value)}/></Field>
      {type === 'in' && <><Field label="單價"><input required min="0" step="0.01" type="number" inputMode="numeric" pattern="[0-9]*" value={price} onChange={(e) => setPrice(e.target.value)}/></Field><Field label="供應商"><EditableCombo options={supplierOptions} value={supplier} onChange={setSupplier} placeholder="選擇或輸入新供應商"/></Field></>}</div>
      {type === 'in' && <TotalPreview quantity={Number(quantity || 0)} unitPrice={Number(price || 0)} total={totalPrice}/>} 
      <Field label="備註" wide><textarea value={notes} onChange={(e) => setNotes(e.target.value)} /></Field>
      {formError && <p className="form-error">{formError}</p>}
      <button disabled={busy || products.length === 0} className={`button modal-submit ${type === 'in' ? 'inbound' : 'outbound'}`}>{busy ? '處理中…' : `確認${type === 'in' ? '入庫' : '出庫'}`}</button>
    </form>
  </Modal>
}

function ProductPicker({ products, value, onChange, inline = false, disabled = false }: { products: Product[]; value: string; onChange: (value: string) => void; inline?: boolean; disabled?: boolean }) {
  const selected = products.find((product) => product.id === value)
  const display = (product: Product) => `${product.code}｜${product.name}`
  const [query, setQuery] = useState(selected ? display(selected) : '')
  const [open, setOpen] = useState(inline && !selected)
  const inputRef = useRef<HTMLInputElement>(null)
  useEffect(() => { const product = products.find((item) => item.id === value); if (product) setQuery(display(product)) }, [value, products])
  const normalized = query.trim().toLowerCase()
  const matchesSearch = inventorySearch(selected && query === display(selected) ? '' : query)
  const exactBarcode = normalized ? products.find((product) => product.barcode?.trim().toLowerCase() === normalized) : undefined
  const filtered = products.filter((product) => {
    const haystack = `${product.code} ${product.barcode || ''} ${product.name} ${product.brand} ${product.supplier} ${product.category}`.toLowerCase()
    return product !== exactBarcode && matchesSearch(haystack, product.name)
  }).slice(0, exactBarcode ? 9 : 10)
  if (exactBarcode) filtered.unshift(exactBarcode)
  const choose = (product: Product) => { onChange(product.id); setQuery(display(product)); setOpen(false); inputRef.current?.blur() }
  const openPicker = () => {
    if (inline && selected && !open) setQuery('')
    setOpen(true)
  }
  return <div className={`product-picker${inline ? ' product-picker-inline' : ''}`} onBlur={inline ? undefined : () => window.setTimeout(() => setOpen(false), 120)}>
    <div className="product-picker-input">
      <Search/>
      <input ref={inputRef} id={inline ? 'barcode-binding-product' : undefined} required disabled={disabled} role="combobox" aria-expanded={open} aria-controls="product-picker-options" value={query} onFocus={openPicker} onClick={openPicker} onChange={(event) => { setQuery(event.target.value); onChange(''); setOpen(true) }} onKeyDown={(event) => {
        if (event.key !== 'Enter' || event.nativeEvent.isComposing || !open || !normalized) return
        const match = exactBarcode ?? (filtered.length === 1 ? filtered[0] : undefined)
        if (match) {
          event.preventDefault()
          event.stopPropagation()
          choose(match)
        }
      }} placeholder="掃描條碼或搜尋（關鍵字用空格分隔）"/>
      {inline ? <button className="product-picker-toggle" type="button" disabled={disabled} aria-expanded={open} aria-controls="product-picker-options" aria-label={open ? '收起刀具清單' : '展開刀具清單'} onClick={() => {
        if (open) { setOpen(false); inputRef.current?.blur() }
        else openPicker()
      }}>{open ? <ChevronUp/> : <ChevronDown/>}</button> : <ChevronDown/>}
    </div>
    {inline && !open && selected && <p className="barcode-binding-selection"><strong>{selected.code}</strong><span>{selected.name}</span></p>}
    {open && <div className="product-picker-menu" id="product-picker-options" role="listbox">
      {filtered.length === 0 ? <div className="product-picker-empty">找不到符合的刀具</div> : filtered.map((product) => <button type="button" role="option" disabled={disabled} aria-selected={product.id === value} key={product.id} onMouseDown={inline ? undefined : (event) => event.preventDefault()} onClick={() => choose(product)}><span><b>{product.code}</b>{product.name}</span><small>庫存 {formatNumber(product.stock_quantity)} {product.unit}</small></button>)}
    </div>}
  </div>
}

function TotalPreview({ quantity, unitPrice, total, alignWithFields = false }: { quantity: number; unitPrice: number; total: number; alignWithFields?: boolean }) {
  const values = <><strong>${formatMoney(total)}</strong><small>{formatNumber(quantity)} × ${formatMoney(unitPrice)}</small></>
  if (alignWithFields) return <div className="field"><span>採購總價</span><div className="total-preview">{values}</div></div>
  return <div className="total-preview"><span>採購總價</span>{values}</div>
}

// 設定碼取自 XB-6208RB 說明書。頁面一次只顯示一張，避免掃到相鄰選項。
const SCANNER_SETTINGS = [
  { title: '藍牙配對操作', options: [
    { id: 'pair-1', label: '配對碼 I' },
    { id: 'pair-2', label: '配對碼 II' },
  ] },
  { title: '休眠時間設定', options: [
    { id: 'sleep-1', label: '1 分鐘' },
    { id: 'sleep-5', label: '5 分鐘' },
    { id: 'sleep-10', label: '10 分鐘' },
    { id: 'sleep-off', label: '不休眠' },
  ] },
  { title: '聲音設定', options: [
    { id: 'sound-on', label: '開啟聲音' },
    { id: 'sound-off', label: '關閉聲音' },
    { id: 'sound-high', label: '高音' },
    { id: 'sound-medium', label: '中音' },
    { id: 'sound-low', label: '低音' },
  ] },
  { title: 'iOS 鍵盤', options: [
    { id: 'ios-keyboard-toggle', label: '顯示／隱藏 iOS 鍵盤' },
  ] },
]

function ScannerSettings() {
  const [selection, setSelection] = useState({ groupIndex: 0, optionIndex: 0 })
  const group = SCANNER_SETTINGS[selection.groupIndex]
  const option = group.options[selection.optionIndex]
  const keyboardSetting = option.id === 'ios-keyboard-toggle'

  return <section id="barcode-scanner-settings" aria-labelledby="barcode-scanner-settings-title">
    <h2 id="barcode-scanner-settings-title">XB-6208-RB 掃描槍設定</h2>
    <div className="scanner-settings-card">
      <div>
        <div className="scanner-settings-buttons" role="group" aria-label="設定類別">
          {SCANNER_SETTINGS.map(({ title }, groupIndex) => <button key={title} type="button" className="button" aria-pressed={selection.groupIndex === groupIndex} onClick={() => setSelection({ groupIndex, optionIndex: 0 })}>{title}</button>)}
        </div>
        {selection.groupIndex === 0 && <ol className="scanner-pairing-steps">
          <li>用掃描槍依序掃描「配對碼 I」和「配對碼 II」，直到藍燈閃爍。</li>
          <li>手機或平板請到藍牙設定選擇「R&amp;B40」。若使用 USB 接收器，此時插上接收器。藍燈恆亮表示配對完成。</li>
        </ol>}
        {keyboardSetting && <p className="ios-keyboard-toggle-intro">掃描設定碼可切換 iPhone 鍵盤顯示狀態。若鍵盤沒有立刻出現，請返回掃描並重新點一下輸入框。</p>}
        {group.options.length > 1 && <div className="scanner-settings-buttons" role="group" aria-label={group.title}>
          {group.options.map(({ id, label }, optionIndex) => <button key={id} type="button" className="button" aria-pressed={selection.optionIndex === optionIndex} onClick={() => setSelection({ ...selection, optionIndex })}>{label}</button>)}
        </div>}
      </div>
      <figure className="scanner-settings-code">
        <img src={`${import.meta.env.BASE_URL}${keyboardSetting ? 'ios-keyboard-toggle-qr.png' : `scanner-settings/${option.id}.png`}`} width={256} height={256} alt={`${option.label} QR Code`} />
        <figcaption aria-live="polite">{option.label}</figcaption>
        <small>請用 XB-6208-RB 掃描畫面上的設定碼</small>
      </figure>
    </div>
  </section>
}

function BarcodeScanner(props: {
  products: Product[]
  initialBarcode: string
  focusBarcode?: boolean
  close: () => void
} & ({
  editingProductId: string
  applyBarcode: (barcode: string) => void
} | {
  initialSettingsOpen: boolean
  readOnly: boolean
  createWithBarcode: (barcode: string) => void
  linkBarcode: (productId: string, barcode: string, expectedBarcode: string) => Promise<void>
  openStock: (type: MovementType, productId: string, barcode: string) => void
  adjustStocktake: (product: Product, actualQuantity: number, notes: string) => Promise<void>
  editProduct: (product: Product, barcode: string) => void
})) {
  const { products, initialBarcode, close } = props
  const lookup = 'applyBarcode' in props ? null : props
  const pageRef = useRef<HTMLElement>(null)
  const videoRef = useRef<HTMLVideoElement>(null)
  const targetRef = useRef<HTMLSpanElement>(null)
  const resultRef = useRef<HTMLElement>(null)
  const cameraButtonRef = useRef<HTMLButtonElement>(null)
  const barcodeInputRef = useRef<HTMLInputElement>(null)
  const returnToNextScanRef = useRef(false)
  const controlsRef = useRef<{ stop: () => void } | null>(null)
  const audioContextRef = useRef<AudioContext | null>(null)
  const [cameraActive, setCameraActive] = useState(false)
  const [barcode, setBarcode] = useState(initialBarcode)
  const [manualBarcode, setManualBarcode] = useState('')
  const [selectedProductId, setSelectedProductId] = useState('')
  const [error, setError] = useState('')
  const [linking, setLinking] = useState(false)
  const [bindingOpen, setBindingOpen] = useState(false)
  const [pendingOverwrite, setPendingOverwrite] = useState<Product | null>(null)
  const stocktakeDialogRef = useRef<HTMLElement>(null)
  const [stocktake, setStocktake] = useState<{ product: Product; quantity: string; notes: string } | null>(null)
  const [stocktakeConfirming, setStocktakeConfirming] = useState(false)
  const [stocktakeSaving, setStocktakeSaving] = useState(false)
  const stocktakeOpen = stocktake !== null
  const [settingsExpanded, setSettingsExpanded] = useState(lookup?.initialSettingsOpen ?? false)
  const settingsOpen = Boolean(lookup?.readOnly || settingsExpanded)
  const normalizedBarcode = barcode.trim().toLowerCase()
  const barcodeOwner = normalizedBarcode ? products.find((product) => product.barcode?.trim().toLowerCase() === normalizedBarcode) : undefined
  const matchedProduct = barcodeOwner || (lookup ? products.find((product) => product.code.toLowerCase() === normalizedBarcode) : undefined)
  const conflictingProduct = 'applyBarcode' in props && barcodeOwner?.id !== props.editingProductId ? barcodeOwner : undefined
  const stocktakeProduct = stocktake && (products.find((product) => product.id === stocktake.product.id) || stocktake.product)
  const stocktakeQuantity = stocktake ? parseStocktakeQuantity(stocktake.quantity) : null

  // 掃描刀具條碼｜按下相機或查詢時先啟用提示音，音訊等待不阻擋掃描。
  const prepareScanAudio = () => {
    try {
      const AudioContextConstructor = window.AudioContext
        || (window as typeof window & { webkitAudioContext?: typeof AudioContext }).webkitAudioContext
      if (!AudioContextConstructor) return
      if (!audioContextRef.current) audioContextRef.current = new AudioContextConstructor()
      const context = audioContextRef.current
      if (context.state !== 'running') void context.resume().catch(() => undefined)
    } catch { /* 瀏覽器不支援提示音時仍保留視覺提示。 */ }
  }

  const playScanFeedback = async () => {
    navigator.vibrate?.(70)
    const audioContext = audioContextRef.current
    if (!audioContext || audioContext.state === 'closed') return
    try {
      // 掃描成功畫面｜相機切換後再確認音訊已恢復，超過半秒就不補播。
      const requestedAt = performance.now()
      if (audioContext.state !== 'running') await audioContext.resume()
      if (audioContextRef.current !== audioContext || audioContext.state !== 'running' || performance.now() - requestedAt > 500) return
      const startAt = audioContext.currentTime
      const oscillator = audioContext.createOscillator()
      const gain = audioContext.createGain()
      oscillator.frequency.value = 2400
      oscillator.type = 'sine'
      gain.gain.setValueAtTime(.0001, startAt)
      gain.gain.exponentialRampToValueAtTime(.45, startAt + .004)
      gain.gain.setValueAtTime(.45, startAt + .065)
      gain.gain.exponentialRampToValueAtTime(.0001, startAt + .09)
      oscillator.connect(gain).connect(audioContext.destination)
      oscillator.start(startAt)
      oscillator.stop(startAt + .09)
    } catch { /* 提示音播放失敗時仍保留條碼結果和畫面提示。 */ }
  }

  // 「掃描刀具條碼」的「iPhone 後鏡頭連續對焦與適度變焦參數」：裝置不支援時會略過，不影響相機開啟。
  const optimizeBarcodeCamera = async () => {
    const stream = videoRef.current?.srcObject
    if (!(stream instanceof MediaStream)) return
    const track = stream.getVideoTracks()[0]
    if (!track?.getCapabilities) return
    const capabilities = track.getCapabilities() as BarcodeCameraCapabilities
    const applyOptionalConstraint = async (constraint: BarcodeCameraConstraintSet) => {
      try { await track.applyConstraints({ advanced: [constraint] }) }
      catch { /* iPhone／瀏覽器未提供這項相機能力時維持預設設定。 */ }
    }
    if (capabilities.focusMode?.includes('continuous')) await applyOptionalConstraint({ focusMode: 'continuous' })
    if (capabilities.zoom && Number.isFinite(capabilities.zoom.min) && Number.isFinite(capabilities.zoom.max)) {
      const preferredZoom = Math.min(capabilities.zoom.max, Math.max(capabilities.zoom.min, 1.35))
      await applyOptionalConstraint({ zoom: preferredZoom })
    }
  }

  const stopCamera = () => {
    controlsRef.current?.stop()
    controlsRef.current = null
    if (videoRef.current?.srcObject instanceof MediaStream) videoRef.current.srcObject.getTracks().forEach((track) => track.stop())
    if (videoRef.current) videoRef.current.srcObject = null
    setCameraActive(false)
  }

  useEffect(() => () => {
    controlsRef.current?.stop()
    controlsRef.current = null
    if (videoRef.current?.srcObject instanceof MediaStream) videoRef.current.srcObject.getTracks().forEach((track) => track.stop())
    const audioContext = audioContextRef.current
    audioContextRef.current = null
    if (audioContext) void audioContext.close().catch(() => undefined)
  }, [])

  useEffect(() => {
    if (pageRef.current) pageRef.current.inert = stocktakeOpen
    if (stocktakeOpen) {
      const dialog = stocktakeDialogRef.current?.closest('.modal')
      dialog?.scrollTo(0, 0)
      if (!dialog?.contains(document.activeElement)) dialog?.querySelector<HTMLButtonElement>('.modal-head button')?.focus({ preventScroll: true })
      return
    }
    if (bindingOpen) {
      pageRef.current?.scrollIntoView({ block: 'start' })
      return
    }
    if (!barcode) return
    const frame = window.requestAnimationFrame(() => {
      const target = returnToNextScanRef.current ? cameraButtonRef.current : resultRef.current
      returnToNextScanRef.current = false
      target?.scrollIntoView({ behavior: 'smooth', block: 'nearest' })
    })
    return () => window.cancelAnimationFrame(frame)
  }, [barcode, bindingOpen, pendingOverwrite, stocktakeOpen, stocktakeConfirming, settingsOpen])

  const startCamera = async () => {
    setError(''); setBarcode(''); setSelectedProductId('')
    if (!window.isSecureContext || !navigator.mediaDevices?.getUserMedia) {
      setError('此瀏覽器無法開啟相機。請使用正式 HTTPS 網址，或手動輸入條碼。')
      return
    }
    stopCamera()
    let stream: MediaStream | undefined
    let timer: number | undefined
    const controls = {
      stop: () => {
        window.clearTimeout(timer)
        stream?.getTracks().forEach((track) => track.stop())
      },
    }
    controlsRef.current = controls
    try {
      prepareScanAudio()
      const [{ BrowserMultiFormatReader }, { DecodeHintType }] = await Promise.all([
        import('@zxing/browser'),
        import('@zxing/library'),
      ])
      const video = videoRef.current
      if (!video || controlsRef.current !== controls) return
      // 刀具掃碼視窗｜更密集地搜尋 QR 定位圖案，並縮短失敗後等待下一次取像的時間。
      const hints = new Map([[DecodeHintType.TRY_HARDER, true]])
      const reader = new BrowserMultiFormatReader(hints)
      const fullCanvas = document.createElement('canvas')
      const fullContext = fullCanvas.getContext('2d', { willReadFrequently: true })
      if (!fullContext) throw new Error('無法讀取相機影像')
      const qrCanvas = document.createElement('canvas')
      const qrContext = qrCanvas.getContext('2d', { willReadFrequently: true })
      // 刀具掃碼視窗｜將可見黃框換算成原始影像座標，包含 object-fit: cover 裁掉的畫面偏移。
      const readTargetQr = async () => {
        const target = targetRef.current
        const { videoWidth, videoHeight } = video
        if (!target || !qrContext || video.readyState < HTMLMediaElement.HAVE_CURRENT_DATA || !videoWidth || !videoHeight) return ''
        const preview = video.getBoundingClientRect()
        if (!preview.width || !preview.height) return ''
        const frame = target.getBoundingClientRect()
        const scale = Math.max(preview.width / videoWidth, preview.height / videoHeight)
        const imageLeft = preview.left + (preview.width - videoWidth * scale) / 2
        const imageTop = preview.top + (preview.height - videoHeight * scale) / 2
        const left = Math.max(0, Math.floor((frame.left - imageLeft) / scale))
        const top = Math.max(0, Math.floor((frame.top - imageTop) / scale))
        const sourceWidth = Math.min(videoWidth, Math.ceil((frame.right - imageLeft) / scale)) - left
        const sourceHeight = Math.min(videoHeight, Math.ceil((frame.bottom - imageTop) / scale)) - top
        if (sourceWidth < 32 || sourceHeight < 32) return ''

        const outputScale = Math.min(1, 960 / Math.max(sourceWidth, sourceHeight))
        const outputWidth = Math.round(sourceWidth * outputScale)
        const outputHeight = Math.round(sourceHeight * outputScale)
        const padding = Math.ceil(Math.min(outputWidth, outputHeight) / 16)
        const canvasWidth = outputWidth + padding * 2
        const canvasHeight = outputHeight + padding * 2
        if (qrCanvas.width !== canvasWidth || qrCanvas.height !== canvasHeight) {
          qrCanvas.width = canvasWidth
          qrCanvas.height = canvasHeight
        }
        try {
          qrContext.fillStyle = '#fff'
          qrContext.fillRect(0, 0, canvasWidth, canvasHeight)
          qrContext.drawImage(video, left, top, sourceWidth, sourceHeight, padding, padding, outputWidth, outputHeight)
          const image = qrContext.getImageData(0, 0, canvasWidth, canvasHeight)
          const { scanQr } = await import('./lib/scanQr')
          if (controlsRef.current !== controls) return ''
          return await scanQr(image)
        } catch { return '' }
      }
      stream = await navigator.mediaDevices.getUserMedia({
        audio: false,
        video: {
          facingMode: { ideal: 'environment' },
          width: { ideal: 1920 },
          height: { ideal: 1080 },
          frameRate: { ideal: 30, max: 30 },
          aspectRatio: { ideal: 16 / 9 },
        },
      })
      if (videoRef.current !== video || controlsRef.current !== controls) {
        controls.stop()
        return
      }
      video.srcObject = stream
      await video.play()
      if (controlsRef.current !== controls) return
      await optimizeBarcodeCamera()
      if (controlsRef.current !== controls) return
      setCameraActive(true)

      // 刀具掃碼視窗｜每次依目前影像尺寸取像，單一解碼器失敗時仍繼續掃描。
      const scanFrame = async () => {
        if (controlsRef.current !== controls) return
        const { videoWidth, videoHeight } = video
        let value = ''
        if (video.readyState >= HTMLMediaElement.HAVE_CURRENT_DATA && videoWidth && videoHeight) {
          if (fullCanvas.width !== videoWidth || fullCanvas.height !== videoHeight) {
            fullCanvas.width = videoWidth
            fullCanvas.height = videoHeight
          }
          try {
            fullContext.drawImage(video, 0, 0)
            value = reader.decodeFromCanvas(fullCanvas).getText().trim()
          } catch { /* 全畫面未解碼，改試黃框內的 QR Code。 */ }
          value ||= await readTargetQr()
        }
        if (controlsRef.current !== controls) return
        if (!value) {
          timer = window.setTimeout(scanFrame, 250)
          return
        }
        stopCamera()
        setBarcode(value)
        setManualBarcode('')
        void playScanFeedback()
      }
      timer = window.setTimeout(scanFrame, 250)
    } catch (cameraError) {
      if (controlsRef.current !== controls) return
      stopCamera()
      const name = (cameraError as { name?: string })?.name
      setError(name === 'NotAllowedError'
        ? '相機權限被拒絕。請在 iPhone 的網站設定中允許相機後再試一次。'
        : name === 'NotFoundError'
          ? '找不到可使用的相機。'
          : name === 'NotReadableError'
            ? '相機目前被其他程式占用，請關閉其他相機程式後再試。'
            : `無法啟動條碼掃描：${messageFor(cameraError)}`)
    }
  }

  const useManualBarcode = () => {
    const value = manualBarcode.trim()
    if (!value) { setError('請輸入條碼內容'); return }
    prepareScanAudio()
    stopCamera(); setError(''); setBarcode(value); setManualBarcode(''); setSelectedProductId('')
    void playScanFeedback()
  }

  const requestBinding = () => {
    const product = products.find((item) => item.id === selectedProductId)
    if (!product || !normalizedBarcode) { setError('請先選擇要綁定的刀具'); return }
    const previousBarcode = product.barcode?.trim()
    setError('')
    if (previousBarcode && previousBarcode.toLowerCase() !== normalizedBarcode) {
      setPendingOverwrite(product)
      return
    }
    void bindExistingProduct(product)
  }

  const bindExistingProduct = async (product: Product) => {
    if (!lookup || linking) return
    setError('')
    setLinking(true)
    try {
      await lookup.linkBarcode(product.id, barcode, product.barcode || '')
      setPendingOverwrite(null)
      setBindingOpen(false)
    }
    catch (linkError) { setError(messageFor(linkError)) }
    finally { setLinking(false) }
  }

  const cancelOverwrite = () => {
    if (linking) return
    setError('')
    setPendingOverwrite(null)
  }

  const returnToScan = () => {
    if (linking) return
    setError('')
    setBindingOpen(false)
  }

  const closeScanStocktake = () => {
    if (stocktakeSaving) return
    setError('')
    setStocktake(null)
  }

  const cancelScanStocktakeConfirmation = () => {
    if (stocktakeSaving) return
    setError('')
    setStocktakeConfirming(false)
  }

  const saveScanStocktake = async () => {
    if (!lookup || !stocktake || !stocktakeProduct || stocktakeQuantity === null || stocktakeSaving) return
    setError('')
    setStocktakeSaving(true)
    try {
      await lookup.adjustStocktake(stocktakeProduct, stocktakeQuantity, stocktake.notes)
      // 盤點完成後把下一次掃描的按鈕帶回手機可見範圍。
      returnToNextScanRef.current = true
      setStocktakeConfirming(false)
      setStocktake(null)
    } catch (saveError) {
      setError(messageFor(saveError))
    } finally {
      setStocktakeSaving(false)
    }
  }

  const submitScanStocktake = (event: FormEvent) => {
    event.preventDefault()
    if (!stocktakeProduct || stocktakeQuantity === null || stocktakeSaving) return
    setError('')
    if (stocktakeQuantity === stocktakeProduct.stock_quantity) void saveScanStocktake()
    else setStocktakeConfirming(true)
  }

  const scanStep = !pendingOverwrite && !bindingOpen
  const cameraButtonLabel = cameraActive ? '停止相機' : barcode ? '掃描下一筆' : '開啟相機掃描'
  const scannerTitle = pendingOverwrite ? '覆蓋刀具條碼' : bindingOpen ? '綁定現有刀具' : lookup ? '掃描條碼' : '重新掃碼'
  const closeStep = pendingOverwrite ? cancelOverwrite : bindingOpen ? returnToScan : () => { stopCamera(); close() }
  const stocktakeDialog = stocktake && stocktakeProduct && <Modal title={stocktakeConfirming ? '確認更新庫存數量' : '掃碼盤點'} close={stocktakeConfirming ? cancelScanStocktakeConfirmation : closeScanStocktake}>
    <section ref={stocktakeDialogRef}>
      {stocktakeConfirming && stocktakeQuantity !== null ? <StocktakeConfirmation changes={[{ product: stocktakeProduct, actual: stocktakeQuantity }]} error={error} saving={stocktakeSaving} cancel={cancelScanStocktakeConfirmation} confirm={() => void saveScanStocktake()}/> : <>
      <div className="barcode-product-card">
        <div><span>{stocktakeProduct.code}</span><strong>{stocktakeProduct.name}</strong></div>
        <p>目前庫存 <b>{formatNumber(stocktakeProduct.stock_quantity)} {stocktakeProduct.unit}</b></p>
      </div>
      <form onSubmit={submitScanStocktake}>
        <div className="form-grid barcode-stocktake-fields">
          <Field label={`實際數量`}><input type="text" inputMode="numeric" required disabled={stocktakeSaving} value={stocktake.quantity} onChange={(event) => { setStocktake({ ...stocktake, quantity: event.target.value }); setError('') }}/></Field>
          <Field label="盤點備註"><input  disabled={stocktakeSaving} value={stocktake.notes} onChange={(event) => setStocktake({ ...stocktake, notes: event.target.value })}/></Field>
        </div>
        {error && <div className="form-error modal-tool-error" role="alert">{error}</div>}
        <div className="modal-tool-actions">
          <button className="button barcode-stocktake-return" type="button" disabled={stocktakeSaving} onClick={closeScanStocktake}>返回掃描結果</button>
          <button className="button primary" type="submit" disabled={stocktakeQuantity === null || stocktakeSaving}><Save/>{stocktakeSaving ? '儲存中…' : '完成盤點'}</button>
        </div>
      </form>
      </>}
    </section>
  </Modal>
  const content = pendingOverwrite ? <section>
      <p className="modal-intro">此刀具已有條碼。確認覆蓋後，會改用下方的新條碼。</p>
      <div className="modal-replacement-details">
        <strong>{pendingOverwrite.code} · {pendingOverwrite.name}</strong>
        <div className="modal-replacement-original"><strong>原條碼</strong><br />{pendingOverwrite.barcode.trim()}</div>
        <div className="modal-replacement-incoming"><strong>新條碼</strong><br />{barcode.trim()}</div>
      </div>
      {error && <div className="form-error modal-tool-error" role="alert">{error}</div>}
      <div className="modal-tool-actions">
        <button className="button modal-replacement-cancel" type="button" autoFocus disabled={linking} onClick={cancelOverwrite}>取消</button>
        <button className="button modal-replacement-confirm" type="button" disabled={linking} onClick={() => void bindExistingProduct(pendingOverwrite)}>{linking ? '覆蓋中…' : '確認覆蓋'}</button>
      </div>
    </section> : bindingOpen ? <section className="barcode-binding-step">
      <p className="barcode-binding-code">待綁定條碼 <strong>{barcode}</strong></p>
      <div className="field wide">
        <span><label htmlFor="barcode-binding-product">搜尋刀具</label></span>
        <ProductPicker products={products} value={selectedProductId} onChange={setSelectedProductId} inline disabled={linking} />
      </div>
      {error && <p className="form-error barcode-scanner-error" role="alert">{error}</p>}
      <div className="barcode-binding-actions">
        <button className="button" type="button" disabled={linking} onClick={returnToScan}>返回掃描結果</button>
        <button className="button scan-button" type="button" disabled={!selectedProductId || linking} onClick={requestBinding}><Save/>{linking ? '綁定中…' : '確認綁定'}</button>
      </div>
    </section> : <div className="barcode-scan-flow">
    <div className="barcode-scan-area" role="group" aria-label="掃描區">
      <div className={`barcode-camera ${cameraActive ? 'is-active' : ''}`} aria-hidden={!cameraActive}>
        <video ref={videoRef} muted playsInline aria-label="條碼掃描相機畫面" />
        {cameraActive && <><span ref={targetRef} className="barcode-target" aria-hidden="true"/><span className="barcode-scanning-label"><ScanBarcode/>掃描中</span></>}
      </div>
      <div className="barcode-manual-test">
        <label htmlFor="scanner-barcode-input">條碼槍掃碼／手動輸入</label>
        <div className="barcode-scan-controls">
          <input ref={barcodeInputRef} id="scanner-barcode-input" autoFocus={props.focusBarcode} value={manualBarcode} onChange={(event) => setManualBarcode(event.target.value)} onKeyDown={(event) => event.key === 'Enter' && (event.preventDefault(), useManualBarcode())} placeholder="輸入條碼" autoComplete="off"/>
          <div className="barcode-scan-buttons">
            <button className="barcode-query-button" type="button" aria-label="查詢" title="查詢" onClick={useManualBarcode}><Search aria-hidden="true"/></button>
            <button className="barcode-reader-button" type="button" aria-label="使用條碼槍" title="使用條碼槍" onClick={() => barcodeInputRef.current?.focus()}><Barcode aria-hidden="true"/></button>
            <button ref={cameraButtonRef} className={`barcode-camera-button${cameraActive ? ' is-active' : ''}`} type="button" aria-label={cameraButtonLabel} title={cameraButtonLabel} onClick={() => cameraActive ? stopCamera() : void startCamera()}>{cameraActive ? <X aria-hidden="true"/> : <Camera aria-hidden="true"/>}</button>
            <button className="barcode-settings-button" type="button" aria-label="掃描槍設定" title="掃描槍設定" onClick={() => { stopCamera(); setSettingsExpanded(true) }}><Wrench aria-hidden="true"/></button>
          </div>
        </div>
      </div>
      {!stocktakeOpen && error && <p className="form-error barcode-scanner-error" role="alert">{error}</p>}
    </div>

    {barcode && <section ref={resultRef} className={`barcode-result ${matchedProduct ? 'matched' : 'unmatched'}`} aria-label="掃描結果">
      <div className="barcode-result-code"><span>{matchedProduct ? '掃描成功' : lookup ? '未綁定條碼' : '掃描結果'}</span><strong>{barcode}</strong></div>
      {'applyBarcode' in props ? (conflictingProduct
        ? <p className="form-error" role="alert">此條碼已綁定 {conflictingProduct.code}「{conflictingProduct.name}」，請掃描其他條碼。</p>
        : <button className="button primary barcode-apply-result" type="button" onClick={() => props.applyBarcode(barcode.trim())}><ClipboardCheck/>使用此條碼</button>)
      : matchedProduct ? <>
        <div className="barcode-product-card">
          <div><span>{matchedProduct.code}</span><strong>{matchedProduct.name}</strong><small>{matchedProduct.category}・{matchedProduct.brand || '未設定廠牌'}</small></div>
          <p>目前庫存 <b>{formatNumber(matchedProduct.stock_quantity)} {matchedProduct.unit}</b></p>
        </div>
        <div className="barcode-result-actions">
          <div>
            <button className="button inbound" type="button" onClick={() => props.openStock('in', matchedProduct.id, barcode)}><ArrowDownToLine/>入庫</button>
            <button className="button outbound" type="button" onClick={() => props.openStock('out', matchedProduct.id, barcode)}><ArrowUpFromLine/>出庫</button>
          </div>
          <div>
            <button className="button stocktake-barcode-action" type="button" onClick={() => { stopCamera(); setError(''); setStocktake({ product: matchedProduct, quantity: '', notes: '' }) }}><ClipboardCheck/>盤點</button>
            <button className="button edit-barcode-action" type="button" onClick={() => props.editProduct(matchedProduct, barcode)}><Pencil/>編輯</button>
          </div>
        </div>
      </> : <>
        <div className="barcode-unmatched-message"><ScanBarcode/><div><strong>尚未綁定任何刀具</strong><span>可以建立新刀具，或從現有刀具中選擇一筆綁定。</span></div></div>
        <button className="button primary barcode-create-product" type="button" onClick={() => props.createWithBarcode(barcode)}><Plus/>以此條碼建立新刀具</button>
        <button className="button scan-button barcode-link-existing" type="button" onClick={() => { setError(''); setBindingOpen(true) }}>綁定現有刀具</button>
      </>}
    </section>}
    </div>

  const closeSettings = () => setSettingsExpanded(false)
  const scannerContent = settingsOpen ? <ScannerSettings /> : content
  if (!lookup) return <Modal title={scannerTitle} close={settingsOpen ? closeSettings : closeStep} size="barcode-scanner-modal">
    {scannerContent}
    {settingsOpen && <div className="modal-tool-actions"><button className="button" type="button" onClick={closeSettings}><ArrowLeft aria-hidden="true"/>返回掃描</button></div>}
  </Modal>

  const returnToScanner = settingsOpen && !lookup.readOnly
  const backLabel = returnToScanner ? '返回掃描' : scanStep ? '返回' : '上一步'
  return <><section className="page-content barcode-scanner-page" ref={pageRef} aria-labelledby="barcode-scanner-title">
    <PageTitle eyebrow="BARCODE SCAN" title={scannerTitle} titleId="barcode-scanner-title" actions={
      <button className="button barcode-scanner-back" type="button" aria-label={backLabel} title={backLabel} onClick={returnToScanner ? closeSettings : closeStep} disabled={stocktakeSaving || linking}><ArrowLeft aria-hidden="true"/><span>{backLabel}</span></button>
    } />
    <div className="barcode-scanner-surface">{scannerContent}</div>
  </section>
  {stocktakeDialog}
  </>
}

function ProductModal({ product, copyFrom, products, inventoryLoaded, initialBarcode = '', close, save }: { product: Product | null; copyFrom?: Product; products: Product[]; inventoryLoaded: boolean; initialBarcode?: string; close: () => void; save: (input: ProductInput) => Promise<void> }) {
  const [data, setData] = useState<ProductInput>(() => {
    const source = product ?? copyFrom
    const defaults = blankProduct()
    if (!source) return { ...defaults, barcode: initialBarcode }
    const { specification, size, chipbreaker, material, brand, supplier, category, unit } = source
    return {
      ...defaults, specification, size, chipbreaker, material, brand, supplier, category, unit,
      barcode: product?.barcode || '', notes: product?.notes ?? '', purchased_at: product ? product.purchased_at || defaults.purchased_at : '',
    }
  })
  const [initialQuantityInput, setInitialQuantityInput] = useState('')
  const [busy, setBusy] = useState(false)
  const [formError, setFormError] = useState('')
  const [qrPreview, setQrPreview] = useState<{ barcode: string; image: string } | null>(null)
  const [qrPreviewError, setQrPreviewError] = useState('')
  const [rescanOpen, setRescanOpen] = useState(false)
  const [regenerateConfirming, setRegenerateConfirming] = useState(false)
  const set = <K extends keyof ProductInput>(key: K, value: ProductInput[K]) => setData((old) => ({ ...old, [key]: value }))
  const name = composeProductName(data.category, data.specification, data.size, data.chipbreaker, data.material)
  const initialQuantity = Number(initialQuantityInput)
  const initialTotalPrice = initialQuantity * data.initial_unit_price
  const categoryProducts = products.filter((item) => item.category === data.category)
  const uniqueValues = (items: Product[], key: 'specification' | 'size' | 'chipbreaker' | 'material' | 'brand' | 'supplier' | 'unit') => Array.from(new Set(items.map((item) => item[key].trim()).filter(Boolean))).sort((a, b) => a.localeCompare(b, 'zh-Hant', { numeric: true }))
  const specificationOptions = uniqueValues(categoryProducts, 'specification')
  const specification = data.specification.trim().toUpperCase()
  const sizeProducts = data.category === '刀片'
    ? categoryProducts.filter((item) => specification && item.specification.trim().toUpperCase() === specification)
    : categoryProducts
  const sizeOptions = uniqueValues(sizeProducts, 'size')
  const chipbreakerOptions = uniqueValues(categoryProducts, 'chipbreaker')
  const materialOptions = uniqueValues(categoryProducts, 'material')
  const brandOptions = uniqueValues(products, 'brand')
  const supplierOptions = uniqueValues(products, 'supplier')
  const unitOptions = uniqueValues(products, 'unit')
  const barcode = data.barcode.trim()
  const normalizedBarcode = barcode.toLowerCase()
  const barcodeOwner = normalizedBarcode ? products.find((item) => item.id !== product?.id && item.barcode?.trim().toLowerCase() === normalizedBarcode) : undefined
  const checkingBarcode = !product && Boolean(barcode) && !inventoryLoaded
  const duplicateBarcode = !product ? barcodeOwner : undefined
  const previewBarcode = checkingBarcode || duplicateBarcode ? '' : barcode
  useEffect(() => {
    let cancelled = false
    setQrPreview(null); setQrPreviewError('')
    if (!previewBarcode) return
    void createQrCodeDataUrl(previewBarcode).then((image) => {
      if (!cancelled) setQrPreview({ barcode: previewBarcode, image })
    }).catch(() => {
      if (!cancelled) setQrPreviewError('QR Code 產生失敗，請重新產生或重新輸入條碼')
    })
    return () => { cancelled = true }
  }, [previewBarcode])
  const generateBarcode = (currentBarcode: string) => {
    setFormError('')
    try { set('barcode', generateUniqueToolBarcode([...products.map((item) => item.barcode), currentBarcode])) }
    catch (error) { setFormError(messageFor(error)) }
  }
  const requestGenerateBarcode = () => {
    const currentBarcode = data.barcode.trim()
    if (product && currentBarcode) setRegenerateConfirming(true)
    else generateBarcode(currentBarcode)
  }
  const changeCategory = (category: ProductCategory) => setData((old) => ({
    ...old,
    category,
    size: category === '刀片' || category === '鑽銑刀' ? old.size : '',
    chipbreaker: category === '刀片' ? old.chipbreaker : '',
    material: category === '刀片' || category === '鑽銑刀' ? old.material : '',
    unit: category === '刀片' ? '片' : category === '其他' ? '件' : '支',
  }))
  const submit = async (e: FormEvent) => {
    e.preventDefault(); setFormError('')
    if (checkingBarcode || duplicateBarcode) return
    if (!product) {
      const missingFields = [
        { label: '廠牌', value: data.brand },
        { label: '供應商', value: data.supplier },
        { label: '單位', value: data.unit },
        { label: '購入日期', value: data.purchased_at },
      ].filter(({ value }) => !value.trim())
      if (missingFields.length) {
        setFormError(`請填寫${missingFields.map(({ label }) => label).join('、')}`)
        return
      }
      if (!initialQuantityInput || !Number.isInteger(initialQuantity) || initialQuantity < 0) {
        setFormError('請輸入 0 或大於 0 的整數數量')
        return
      }
    }
    if (!data.specification.trim()) { setFormError('規格為必填欄位'); return }
    if (barcodeOwner) { setFormError('這個條碼已綁定其他刀具'); return }
    if ((data.category === '刀片' || data.category === '鑽銑刀') && !data.size.trim()) { setFormError('此分類需要輸入尺寸'); return }
    if ((data.category === '刀片' || data.category === '鑽銑刀') && !data.material.trim()) { setFormError('此分類需要輸入材質'); return }
    setBusy(true)
    try { await save(product ? data : { ...data, initial_quantity: initialQuantity }) } catch (err) { setFormError(messageFor(err)); setBusy(false) }
  }
  if (product && rescanOpen) return <BarcodeScanner products={products} editingProductId={product.id} initialBarcode="" close={() => setRescanOpen(false)} applyBarcode={(barcode) => {
    set('barcode', barcode)
    setFormError('')
    setRescanOpen(false)
  }} />

  if (regenerateConfirming) {
    const cancel = () => setRegenerateConfirming(false)
    return <Modal title="確認重新產生條碼" close={cancel}>
      <p className="modal-intro">確認後，新條碼會填入編輯表單。按下「儲存」後才會更新刀具。</p>
      <div className="modal-replacement-details">
        <div className="modal-replacement-original"><strong>目前條碼</strong><br />{data.barcode.trim()}</div>
      </div>
      <div className="modal-tool-actions">
        <button className="button modal-replacement-cancel" type="button" autoFocus onClick={cancel}>取消</button>
        <button className="button modal-replacement-confirm" type="button" onClick={() => { generateBarcode(data.barcode.trim()); setRegenerateConfirming(false) }}>確認重新產生</button>
      </div>
    </Modal>
  }

  const hasBarcode = Boolean(barcode)
  const generateBarcodeLabel = hasBarcode ? '重新產生條碼' : '自動產生條碼'
  return <Modal close={() => { if (!busy) close() }} title={product ? '編輯刀具' : '新增品項'} size={`large product-form-modal ${product ? 'product-edit-modal' : 'product-create-modal'}`}>
    <form onSubmit={submit} onKeyDown={preventInputEnterSubmit}>
      {copyFrom && <p className="modal-intro">已帶入 {copyFrom.code} 的刀具欄位。請填寫本次的購入日期與期初數量。</p>}
      <div className="form-grid">
        <Field label="編號" className="product-identity-field"><input disabled value={product?.code || '儲存後自動產生'} /></Field>
      </div>
      <Field label="條碼" className="product-identity-field" wide>
        <div className="barcode-generator">
          <div className="barcode-generator-entry">
            <div>
              <div className="barcode-input"><ScanLine aria-hidden="true"/><input value={data.barcode} onChange={(event) => set('barcode', event.target.value.trimStart())} placeholder="掃描/手動輸入/自動產生" autoComplete="off" aria-invalid={duplicateBarcode ? true : undefined} aria-describedby={duplicateBarcode || checkingBarcode ? 'product-barcode-status' : undefined} /></div>
              {/* {!product && <small className="product-create-field-hint">可掃描、手動輸入或自動產生</small>} */}
            </div>
            <div className="barcode-generator-actions">
              <button className={`button ${hasBarcode ? 'barcode-regenerate-button' : 'barcode-generate-button'}`} type="button" aria-label={generateBarcodeLabel} title={generateBarcodeLabel} onClick={requestGenerateBarcode} disabled={busy}>{hasBarcode ? <RefreshCw aria-hidden="true"/> : <WandSparkles aria-hidden="true"/>}</button>
              {product && <button className="button barcode-rescan-button" type="button" aria-label="重新掃碼" title="重新掃碼" onClick={() => setRescanOpen(true)} disabled={busy}><Camera aria-hidden="true"/></button>}
            </div>
          </div>
          {checkingBarcode && <p id="product-barcode-status" className="product-create-field-hint" role="status">刀具清單尚未載入，暫時無法確認條碼。</p>}
          {duplicateBarcode && <p id="product-barcode-status" className="form-error barcode-qr-error" role="alert">這個條碼已綁定其他刀具（{duplicateBarcode.code}）。</p>}
          {previewBarcode && <figure className="product-qr-preview">
            <div>{qrPreview?.barcode === previewBarcode ? <img src={qrPreview.image} alt={`條碼 ${previewBarcode} 的 QR Code`}/> : <QrCode aria-hidden="true"/>}</div>
            <figcaption><strong>QR Code 預覽</strong><span>{previewBarcode}</span><small>QR Code 與條碼號碼使用相同內容</small></figcaption>
          </figure>}
          {previewBarcode && qrPreviewError && <p className="form-error barcode-qr-error">{qrPreviewError}</p>}
        </div>
      </Field>
      <div className="form-grid">
        <Field label="品名" className="product-identity-field"><input className="composed-name" disabled value={name || '自動組合'} /></Field>
        <Field label="分類"><select required value={data.category} onChange={(e) => { changeCategory(e.target.value as ProductCategory); e.currentTarget.blur() }}>{PRODUCT_CATEGORIES.map((category) => <option key={category} value={category}>{category}</option>)}</select></Field>
      </div>
      <div className="form-grid dynamic-fields">
        <Field label="規格"><EditableCombo options={specificationOptions} required value={data.specification} onChange={(value) => set('specification', value.toUpperCase())} placeholder={data.category === '刀片' ? 'ex. VNMG' : data.category === '鑽銑刀' ? 'ex. EMM4100' : '選擇或輸入新規格'}/></Field>
        {(data.category === '刀片' || data.category === '鑽銑刀') && <Field label="尺寸"><EditableCombo options={sizeOptions} required value={data.size} onChange={(value) => set('size', value.toUpperCase())} placeholder={data.category === '刀片' ? 'ex. 160404' : '輸入切削直徑值'}/></Field>}
        {data.category === '刀片' && <Field label="斷屑槽"><EditableCombo options={chipbreakerOptions} value={data.chipbreaker} onChange={(value) => set('chipbreaker', value.toUpperCase())} placeholder="ex. MS (無則留空)"/></Field>}
        {(data.category === '刀片' || data.category === '鑽銑刀') && <Field label="材質"><EditableCombo options={materialOptions} required value={data.material} onChange={(value) => set('material', value.toUpperCase())} placeholder={data.category === '刀片' ? 'ex. PR1535' : 'ex. 鎢鋼'}/></Field>}
      </div>
      <div className="form-grid common-fields">
        <Field label="廠牌"><EditableCombo options={brandOptions} required={!product} value={data.brand} onChange={(value) => set('brand', value)} placeholder="選擇或輸入新廠牌"/></Field>
        <Field label="供應商"><EditableCombo options={supplierOptions} required={!product} value={data.supplier} onChange={(value) => set('supplier', value)} placeholder="選擇或輸入新供應商"/></Field>
        <Field label="單位"><EditableCombo options={unitOptions} required value={data.unit} onChange={(value) => set('unit', value)} placeholder="片"/></Field>
      </div>
      {!product && <fieldset className="initial-stock" aria-label="目前庫存">
        <div className="form-grid three">
          <Field label="數量"><input required min="0" step="1" type="number" inputMode="numeric" pattern="[0-9]*" value={initialQuantityInput} onChange={(e) => setInitialQuantityInput(e.target.value)}/></Field>
          <Field label="單價" ><input min="0" step="0.01" type="number" inputMode="numeric" pattern="[0-9]*" value={data.initial_unit_price || ''} onChange={(e) => set('initial_unit_price', Number(e.target.value))} placeholder="可留空"/></Field>
          <Field label="購入日期"><input required type="date" value={data.purchased_at} onChange={(e) => set('purchased_at', e.target.value)}/></Field>
        </div>
        <TotalPreview quantity={initialQuantity} unitPrice={data.initial_unit_price} total={initialTotalPrice} alignWithFields/>
      </fieldset>}
      <Field label="備註" wide><textarea value={data.notes} onChange={(e) => set('notes', e.target.value)} /></Field>
      {formError && <p className="form-error">{formError}</p>}
      <button disabled={busy} className="button modal-submit primary">{busy ? '儲存中…' : '儲存'}</button>
      {initialBarcode && <button disabled={busy} className="button modal-submit scan-button" type="button" onClick={close}>返回條碼掃描</button>}
    </form>
  </Modal>
}

type EditableComboOption = { id: string; value: string; label: string; searchFields: string }

function EditableCombo({ options, value, onChange, placeholder, required = false, disabled = false }: { options: (string | EditableComboOption)[]; value: string; onChange: (value: string) => void; placeholder: string; required?: boolean; disabled?: boolean }) {
  const [open, setOpen] = useState(false)
  const inputRef = useRef<HTMLInputElement>(null)
  const menuId = useId()
  const normalized = value.trim().toLocaleLowerCase('zh-Hant')
  const matchesSearch = inventorySearch(value)
  const filtered = options.filter((option) => typeof option === 'string'
    ? option.toLocaleLowerCase('zh-Hant').includes(normalized) : matchesSearch(option.searchFields, option.value)).slice(0, 20)
  const showOptions = !disabled && open && filtered.length > 0
  const choose = (option: string) => { onChange(option); setOpen(false); inputRef.current?.blur() }
  return <span className="editable-combo" onBlur={(event) => {
    if (!event.currentTarget.contains(event.relatedTarget)) window.setTimeout(() => setOpen(false), 120)
  }} onKeyDown={(event) => { if (event.key === 'Escape' && showOptions) { event.stopPropagation(); inputRef.current?.focus(); setOpen(false) } }}>
    <input ref={inputRef} autoComplete="off" required={required} disabled={disabled} role="combobox" aria-autocomplete="list" aria-controls={showOptions ? menuId : undefined} aria-expanded={showOptions} value={value} onFocus={() => setOpen(true)} onClick={() => setOpen(true)} onChange={(event) => { onChange(event.target.value); setOpen(true) }} placeholder={placeholder}/><ChevronDown aria-hidden="true"/>
    {showOptions && <span className="product-picker-menu editable-combo-menu" id={menuId} role="listbox">
      {filtered.map((option) => {
        const optionValue = typeof option === 'string' ? option : option.value
        return <button type="button" role="option" aria-selected={optionValue === value} key={typeof option === 'string' ? option : option.id} onMouseDown={(event) => event.preventDefault()} onClick={() => choose(optionValue)}><span>{typeof option === 'string' ? option : option.label}</span></button>
      })}
    </span>}
  </span>
}

function PriceHistoryModal({ product, movements, close, onSave }: { product: Product; movements: Movement[]; close: () => void; onSave?: (entry: Movement, quantity: number, price: number) => Promise<void> }) {
  const [editing, setEditing] = useState<Movement | null>(null)
  const [quantity, setQuantity] = useState('')
  const [price, setPrice] = useState('')
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState('')
  const entries = priceEntriesFor(product.id, movements)
  const prices = entries.filter(isPurchaseEntry).map((entry) => entry.unit_price || 0)
  const latest = product.unit_price
  const minimum = prices.length ? Math.min(...prices) : product.unit_price
  const maximum = prices.length ? Math.max(...prices) : product.unit_price
  const startEdit = (entry: Movement) => {
    setEditing(entry); setQuantity(String(entry.quantity)); setPrice(String(entry.unit_price ?? 0)); setError('')
  }
  if (editing && onSave) return <Modal close={() => { if (!busy) setEditing(null) }} title={`更正購入紀錄 ${product.code}`} size="price-history">
    <form className="modal-form" onSubmit={async (event) => {
      event.preventDefault(); setError(''); setBusy(true)
      try { await onSave(editing, Number(quantity), Number(price)); setEditing(null) }
      catch (err) { setError(messageFor(err)) }
      finally { setBusy(false) }
    }}>
      <Field label="購入日期"><span>{formatDate(editing.movement_date)}</span></Field>
      <Field label="數量"><input required type="number" inputMode="numeric" min="1" max="2147483647" step="1" value={quantity} onChange={(e) => setQuantity(e.target.value)} disabled={busy}/></Field>
      <Field label="單價"><input required type="number" inputMode="decimal" min="0" max="999999999999.99" step="0.01" value={price} onChange={(e) => setPrice(e.target.value)} disabled={busy}/></Field>
      <TotalPreview quantity={Number(quantity)} unitPrice={Number(price)} total={Number(quantity) * Number(price)} alignWithFields/>
      <p className="muted">目前庫存 {formatNumber(product.stock_quantity)} → {formatNumber(product.stock_quantity + Number(quantity) - editing.quantity)} {product.unit}</p>
      <p className="muted">數量更正將重算歷史庫存餘額，其他出入庫及盤點差額維持原紀錄。</p>
      {error && <p className="form-error" role="alert">{error}</p>}
      <button type="submit" className="button modal-submit primary" disabled={busy}>{busy ? '儲存中…' : '儲存更正'}</button>
      <button type="button" className="button modal-submit" disabled={busy} onClick={() => setEditing(null)}>取消</button>
    </form>
  </Modal>
  return <Modal close={close} title={`歷史價格 ${product.code}`} size="price-history">
    <div className="price-stats">
      <StatCard label="最新" value={formatMoney(latest)} note="目前採購單價" tone="yellow" />
      <StatCard label="最低" value={formatMoney(minimum)} note="歷史最低" />
      <StatCard label="最高" value={formatMoney(maximum)} note="歷史最高" />
    </div>
    <div className={`price-history-table${onSave ? ' editable-price-history' : ''}`}><table className="data-table"><thead><tr><th>購入日期</th><th className="number">單價</th><th className="number">數量</th><th>供應商</th>{onSave && <th aria-label="操作"/>}</tr></thead><tbody>
      {entries.length === 0 ? <EmptyRow colSpan={onSave ? 5 : 4} label="尚無入庫價格紀錄"/> : entries.map((entry, index) => {
        const olderPrice = isPurchaseEntry(entry) ? entries.slice(index + 1).find(isPurchaseEntry)?.unit_price : null
        const difference = olderPrice === null || olderPrice === undefined ? null : (entry.unit_price || 0) - olderPrice
        return <tr key={entry.id}><td className="nowrap">{formatDate(entry.movement_date)}</td><td className="number history-price">{formatMoney(entry.unit_price || 0)}{difference !== null && difference !== 0 && <small className={difference > 0 ? 'price-up' : 'price-down'}>{difference > 0 ? '▲' : '▼'}{formatMoney(Math.abs(difference))}</small>}</td><td className="number muted">{formatNumber(entry.quantity)}</td><td>{isPurchaseEntry(entry) ? entry.supplier || product.supplier || '—' : '盤點調整'}</td>{onSave && <td>{isPurchaseEntry(entry) && <div className="row-actions"><button type="button" title="更正購入紀錄" aria-label={`更正 ${formatDate(entry.movement_date)} 購入紀錄`} onClick={() => startEdit(entry)}><Pencil/></button></div>}</td>}</tr>
      })}
    </tbody></table></div>
  </Modal>
}

function AdminDeleteModal({ request, close }: { request: AdminDeleteRequest; close: (result: boolean) => void }) {
  const [password, setPassword] = useState('')
  const [error, setError] = useState('')
  const [deleting, setDeleting] = useState(false)
  const submit = async (event: FormEvent) => {
    event.preventDefault(); setError('')
    if (!isTestMode && !/^\d{6,}$/.test(password)) { setError('請輸入至少 6 位數字登入密碼'); return }
    setDeleting(true)
    try {
      if (!isTestMode) await verifyOwnerPassword(password)
      await request.execute()
      close(true)
    }
    catch (submitError) { setError(messageFor(submitError)) }
    finally { setDeleting(false) }
  }
  return <Modal title={request.title} close={() => !deleting && close(false)}>
    <div className="admin-delete-warning"><Trash2/><div><strong>{isTestMode ? '刪除本分頁的測試資料' : '此操作無法復原'}</strong><span>{request.description}</span></div></div>
    <form onSubmit={submit} onKeyDown={preventInputEnterSubmit}>
      {!isTestMode && <Field label="登入密碼" wide><input autoFocus type="password" inputMode="numeric" pattern="[0-9]{6,}" autoComplete="current-password" value={password} onChange={(event) => setPassword(event.target.value.replace(/\D/g, ''))} placeholder="至少 6 位數字" disabled={deleting}/></Field>}
      {error && <div className="form-error">{error}</div>}
      <button className="button outbound admin-action" type="submit" disabled={deleting || (!isTestMode && password.length < 4)}><Trash2/>{isTestMode ? deleting ? '正在刪除…' : '確認刪除測試資料' : deleting ? '正在驗證並刪除…' : '驗證登入密碼並刪除'}</button>
    </form>
  </Modal>
}

function AdminDataModal({ close, afterImport }: { close: () => void; afterImport: () => Promise<void> }) {
  const [password, setPassword] = useState('')
  const [preview, setPreview] = useState<WorkbookPreview | null>(null)
  const [fileName, setFileName] = useState('')
  const [confirmation, setConfirmation] = useState('')
  const [busy, setBusy] = useState<'export' | 'parse' | 'import' | null>(null)
  const [message, setMessage] = useState('')
  const [success, setSuccess] = useState(false)

  const exportExcel = async () => {
    setMessage(''); setSuccess(false)
    if (!/^\d{6,}$/.test(password)) { setMessage('請先輸入至少 6 位數字登入密碼'); return }
    setBusy('export')
    try {
      await verifyOwnerPassword(password)
      const result = await exportAllAdminData()
      const { downloadAdminWorkbook } = await import('./lib/adminDataWorkbook')
      await downloadAdminWorkbook(result.data, result.exported_at)
      setSuccess(true); setMessage('完整備份已下載，請保留一份未修改的原始檔')
    } catch (error) { setMessage(messageFor(error)) }
    finally { setBusy(null) }
  }

  const selectFile = async (file?: File) => {
    setPreview(null); setFileName(file?.name || ''); setConfirmation(''); setMessage(''); setSuccess(false)
    if (!file) return
    setBusy('parse')
    try {
      const { parseAdminWorkbook } = await import('./lib/adminDataWorkbook')
      const parsed = await parseAdminWorkbook(file)
      setPreview(parsed); setSuccess(true); setMessage('Excel 格式檢查完成，請確認筆數後再匯入')
    } catch (error) { setMessage(messageFor(error)) }
    finally { setBusy(null) }
  }

  const importExcel = async () => {
    setMessage(''); setSuccess(false)
    if (!/^\d{6,}$/.test(password)) { setMessage('請輸入至少 6 位數字登入密碼'); return }
    if (!preview) { setMessage('請先選擇並檢查 Excel 檔案'); return }
    if (confirmation !== '覆蓋資料') { setMessage('請輸入「覆蓋資料」確認執行'); return }
    setBusy('import')
    try {
      await verifyOwnerPassword(password)
      const counts = await importAllAdminData(preview.payload)
      setSuccess(true)
      const toolCounts = counts?.tool_positions !== undefined || counts?.tool_change_records !== undefined
        ? `、刀具配置 ${counts.tool_positions ?? 0}、換刀紀錄 ${counts.tool_change_records ?? 0}` : ''
      const toolProductCount = counts?.tool_change_product_codes !== undefined ? `、換刀產品編號 ${counts.tool_change_product_codes}` : ''
      setMessage(`匯入完成：刀具 ${counts?.products ?? 0}、出入庫 ${counts?.movements ?? 0}、加工紀錄 ${counts?.production_records ?? 0}、機台資料 ${counts?.machine_profiles ?? 0}、保養維修紀錄 ${counts?.machine_service_records ?? 0}${toolCounts}${toolProductCount} 筆`)
      await afterImport()
      setPreview(null); setFileName(''); setConfirmation('')
    } catch (error) { setMessage(messageFor(error)) }
    finally { setBusy(null) }
  }

  return <Modal title="資料備份／還原" close={() => !busy && close()} size="admin-data">
    <div className="admin-security-note"><LockKeyhole/><div><strong>帳號本人限定功能</strong><span>密碼由 Supabase Auth 重新驗證，不會儲存在瀏覽器或網站程式中。</span></div></div>
    <Field label="登入密碼"><input type="password" inputMode="numeric" pattern="[0-9]{6,}" autoComplete="current-password" value={password} onChange={(event) => setPassword(event.target.value.replace(/\D/g, ''))} placeholder="至少 6 位數字" disabled={Boolean(busy)}/></Field>

    <section className="admin-data-section">
      <div className="admin-data-heading"><Download/><div><strong>1. 匯出完整備份</strong><span>包含刀具、出入庫、加工數量與管理選項</span></div></div>
      <button className="button primary admin-action" type="button" onClick={() => void exportExcel()} disabled={Boolean(busy) || isDemoMode}>{busy === 'export' ? '正在製作 Excel…' : '下載完整 Excel'}</button>
    </section>

    <section className="admin-data-section danger-zone">
      <div className="admin-data-heading"><FileUp/><div><strong>2. 整理後匯入</strong><span>會完整取代目前的雲端資料，請先下載並保留備份</span></div></div>
      <label className="admin-file-picker"><input type="file" accept=".xlsx,.xls" disabled={Boolean(busy)} onChange={(event) => void selectFile(event.target.files?.[0])}/><FileSpreadsheet/><span>{busy === 'parse' ? '正在檢查 Excel…' : fileName || '選擇系統匯出的 Excel'}</span></label>
      {preview && <div className="admin-preview">
        <span><b>{preview.summary.products}</b> 刀具</span><span><b>{preview.summary.movements}</b> 出入庫</span><span><b>{preview.summary.productionRecords}</b> 加工紀錄</span><span><b>{preview.summary.options}</b> 管理選項</span>
        <span><b>{preview.summary.machineProfiles}</b> 機台資料</span><span><b>{preview.summary.machineServiceRecords}</b> 保養維修紀錄</span>
        {preview.summary.toolPositions !== undefined && <span><b>{preview.summary.toolPositions}</b> 刀具配置</span>}
        {preview.summary.toolChanges !== undefined && <span><b>{preview.summary.toolChanges}</b> 換刀紀錄</span>}
        {preview.summary.toolChangeProducts !== undefined && <span><b>{preview.summary.toolChangeProducts}</b> 換刀產品編號</span>}
      </div>}
      {preview && <Field label="輸入「覆蓋資料」確認"><input value={confirmation} onChange={(event) => setConfirmation(event.target.value)} placeholder="覆蓋資料" disabled={Boolean(busy)}/></Field>}
      <button className="button outbound admin-action" type="button" onClick={() => void importExcel()} disabled={Boolean(busy) || !preview || isDemoMode}>{busy === 'import' ? '正在安全匯入…' : '覆蓋並匯入雲端資料'}</button>
    </section>
    {isDemoMode && <p className="form-message">目前是示範模式，連接 Supabase 後才能使用完整備份。</p>}
    {message && <p className={success ? 'admin-success' : 'form-error'}>{message}</p>}
  </Modal>
}

function Field({ label, wide, hint, className, children }: { label: string; wide?: boolean; hint?: string; className?: string; children: ReactNode }) {
  return <label className={`field${wide ? ' wide' : ''}${className ? ` ${className}` : ''}`}>
    <span>{label}</span>
    {children}
    {hint && <small className="product-create-field-hint">{hint}</small>}
  </label>
}

function TableScrollControls() {
  const [isScrolling, setIsScrolling] = useState(false)
  const hideTimer = useRef<number | undefined>(undefined)
  const showControls = useCallback(() => {
    if (hideTimer.current === undefined) setIsScrolling(true)
    window.clearTimeout(hideTimer.current)
    hideTimer.current = window.setTimeout(() => {
      hideTimer.current = undefined
      setIsScrolling(false)
    }, 1800)
  }, [])

  useEffect(() => {
    const mobile = window.matchMedia('(max-width: 620px)')
    const handleScroll = () => {
      if (mobile.matches) showControls()
    }
    window.addEventListener('scroll', handleScroll, { passive: true })
    return () => {
      window.removeEventListener('scroll', handleScroll)
      window.clearTimeout(hideTimer.current)
      hideTimer.current = undefined
    }
  }, [showControls])

  const scrollToTop = () => window.scrollTo({ top: 0, behavior: 'smooth' })
  const scrollToBottom = () => window.scrollTo({ top: (document.scrollingElement ?? document.documentElement).scrollHeight, behavior: 'smooth' })
  return <nav className={`table-scroll-controls${isScrolling ? ' is-scrolling' : ''}`} aria-label="表格快速捲動" onPointerDown={() => {
    if (window.matchMedia('(max-width: 620px)').matches) showControls()
  }}>
    <button type="button" onClick={scrollToTop} aria-label="回到頁面最頂端" title="回到最頂端"><ChevronUp /></button>
    <button type="button" onClick={scrollToBottom} aria-label="前往頁面最底端" title="前往最底端"><ChevronDown /></button>
  </nav>
}

const openDialogs: HTMLElement[] = []
const dialogTabSelector = 'a[href], button, input, select, textarea, summary, [contenteditable], [tabindex]'

function dialogTabStops(dialog: HTMLElement) {
  const controls = [...dialog.querySelectorAll<HTMLElement>(dialogTabSelector)].filter((control) =>
    control.closest('[aria-modal="true"]') === dialog && control.tabIndex >= 0
    && !control.matches(':disabled') && !control.closest('[inert], [hidden]')
    && control.getClientRects().length > 0 && getComputedStyle(control).visibility === 'visible')
  return controls.filter((control, index) => {
    if (!(control instanceof HTMLInputElement) || control.type !== 'radio' || !control.name) return true
    const matchesGroup = (other: HTMLElement) => other instanceof HTMLInputElement && other.type === 'radio'
      && other.name === control.name && other.form === control.form
    const checked = controls.find((other) => matchesGroup(other) && (other as HTMLInputElement).checked)
    return checked ? checked === control : !controls.slice(0, index).some(matchesGroup)
  }).sort((a, b) => (a.tabIndex || Infinity) - (b.tabIndex || Infinity))
}

function Modal({ title, close, size = '', children }: {
  title: string; close: () => void; size?: string; children: ReactNode
}) {
  const dialogRef = useRef<HTMLElement>(null)
  const [returnTo] = useState(() => document.activeElement)
  const closeButton = useRef<HTMLButtonElement>(null)

  useLayoutEffect(() => {
    const dialog = dialogRef.current
    if (!dialog) return
    openDialogs.push(dialog)
    // 讀取與確認視窗先聚焦關閉按鈕，已有刻意指定的焦點則沿用。
    if (!dialog.contains(document.activeElement)) (closeButton.current ?? dialog).focus({ preventScroll: true })
    return () => {
      const wasTop = openDialogs.at(-1) === dialog
      openDialogs.splice(openDialogs.indexOf(dialog), 1)
      if (!wasTop) return
      // 機台詳細資料等視窗關閉後，可能在同一輪直接掛載上一層視窗。
      queueMicrotask(() => {
        const top = openDialogs.at(-1)
        if (top === dialog || (top && top.contains(document.activeElement))) return
        if (returnTo instanceof HTMLElement && returnTo.isConnected && (!top || top.contains(returnTo))
          && !returnTo.matches(':disabled') && returnTo.getClientRects().length) {
          returnTo.focus({ preventScroll: true })
        } else if (top) (dialogTabStops(top)[0] ?? top).focus({ preventScroll: true })
      })
    }
  }, [returnTo])

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      const dialog = dialogRef.current
      if (!dialog || openDialogs.at(-1) !== dialog || event.defaultPrevented || event.isComposing) return
      if (event.key === 'Escape') {
        event.preventDefault()
        close()
      } else if (event.key === 'Tab') {
        const stops = dialogTabStops(dialog)
        const index = stops.findIndex((control) => control === document.activeElement)
        const next = event.shiftKey ? (index <= 0 ? stops.length - 1 : index - 1) : (index >= stops.length - 1 ? 0 : index + 1)
        const target = stops[next] ?? dialog
        event.preventDefault()
        target.focus()
      }
    }
    window.addEventListener('keydown', onKeyDown)
    return () => window.removeEventListener('keydown', onKeyDown)
  }, [close])
  const dismissInput = () => { if (document.activeElement instanceof HTMLElement) document.activeElement.blur() }
  const dismissFromBlankArea = (event: ReactPointerEvent<HTMLElement>) => {
    const target = event.target as HTMLElement
    if (!target.closest('input, select, textarea, button, a, label, [role="option"]')) dismissInput()
  }
  return <div className="modal-backdrop" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && close()}>
    <section ref={dialogRef} tabIndex={-1} className={`modal ${size}`} role="dialog" aria-modal="true" aria-label={title} onPointerDown={dismissFromBlankArea}>
      <div className="modal-head"><h2>{title}</h2><button ref={closeButton} className="icon-button" type="button" onClick={close} aria-label="關閉"><X /></button></div>
      {/* 暫停顯示手機彈窗的鍵盤收合按鈕，待確認是否恢復。
      <button type="button" className="modal-input-dismiss" onClick={dismissInput}><ChevronDown />完成輸入／收起選單</button>
      */}
      {children}
    </section>
  </div>
}

function PageSkeleton() { return <div className="skeleton"><i/><i/><i/></div> }
