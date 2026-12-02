import React, { useEffect, useMemo, useRef, useState } from 'react'
import { createRoot } from 'react-dom/client'
import jsPDF from 'jspdf'
import * as XLSX from 'xlsx'
import {
  Banknote, BarChart3, CalendarCheck, Download, Home, LogOut, Menu, Package, PenLine,
  Receipt, FileText, Save, Search, Settings, ShoppingCart, Trash2, Upload, UserRound, Wrench, ClipboardList, X
} from 'lucide-react'
import { supabase } from './lib/supabase'
import { montarCsvProdutos, lerLinhasPlanilha, mapearColunas, parseNumeroPlanilha, parseAtivoPlanilha } from './lib/planilha'
import './styles.css'

type Page = 'dashboard' | 'caixa' | 'pdv' | 'ordens' | 'financeiro' | 'relatorios' | 'produtos' | 'clientes' | 'romaneios' | 'ordens_servico' | 'historico_cliente' | 'configuracoes'

type Product = {
  id?: string
  user_id?: string
  name: string
  product_code: string | null
  barcode: string | null
  brand: string | null
  cost_price: number
  sale_price: number
  stock: number
  min_stock: number
  is_active?: boolean
}

type Customer = {
  id?: string
  user_id?: string
  name: string
  document: string | null
  phone: string | null
  address: string | null
  notes: string | null
}

type CartItem = {
  product: Product
  quantity: number
  unit_price: number
  discount: number
}

const emptyProduct: Product = {
  name: '',
  product_code: '',
  barcode: '',
  brand: '',
  cost_price: 0,
  sale_price: 0,
  stock: 0,
  min_stock: 0,
  is_active: true
}

const emptyCustomer: Customer = {
  name: '',
  document: '',
  phone: '',
  address: '',
  notes: ''
}

function money(value: number) {
  return Number(value || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })
}

function brDate(value: string) {
  if (!value) return '-'
  return new Date(value).toLocaleDateString('pt-BR')
}

function today() {
  return new Date().toISOString().slice(0, 10)
}

function currentMonth() {
  return new Date().toISOString().slice(0, 7)
}

function firstDayOfMonth(month = currentMonth()) {
  return `${month}-01`
}

function lastDayOfMonth(month = currentMonth()) {
  const [y, m] = month.split('-').map(Number)
  return new Date(y, m, 0).toISOString().slice(0, 10)
}

function dateDaysAgo(days: number) {
  const d = new Date()
  d.setDate(d.getDate() - days)
  return d.toISOString().slice(0, 10)
}

async function getUserId() {
  const { data } = await supabase.auth.getUser()
  return data.user?.id || ''
}

async function getUserEmail() {
  const { data } = await supabase.auth.getUser()
  return data.user?.email || ''
}

async function isHomeShopAccount(user_id: string) {
  if (!user_id) return false

  // HOMEshop pode estar cadastrado como "HOMEshop Assistência Técnica".
  // Por isso, usamos includes em vez de exigir igualdade exata.
  const { data } = await supabase
    .from('store_settings')
    .select('store_name')
    .eq('user_id', user_id)
    .limit(1)
    .maybeSingle()

  const storeName = String(data?.store_name || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, '')
    .toLowerCase()

  if (storeName.includes('homeshop')) return true

  // Fallback para contas cujo nome da loja ainda não foi configurado.
  const email = await getUserEmail()
  return String(email || '').toLowerCase().includes('homeshop')
}

async function getOpenCashSession(user_id: string) {
  // Busca somente a sessão aberta mais recente. Usamos limit(1) para
  // evitar que registros antigos/duplicados façam maybeSingle() retornar erro.
  const { data: openedRows, error } = await supabase
    .from('cash_sessions')
    .select('*')
    .eq('user_id', user_id)
    .eq('status', 'aberto')
    .order('opened_at', { ascending: false })
    .limit(1)

  const opened = openedRows?.[0] || null
  if (opened) return opened
  if (error) return null

  // HOMEshop uses a permanent cash session: if none exists, create one
  // automatically so the operator never needs to open the register manually.
  if (!(await isHomeShopAccount(user_id))) return null

  const { data: created, error: createError } = await supabase
    .from('cash_sessions')
    .insert({
      user_id,
      opened_at: new Date().toISOString(),
      opening_amount: 0,
      status: 'aberto'
    })
    .select()
    .single()

  if (createError || !created) return null

  await supabase.from('financial_entries').insert({
    user_id,
    description: 'Abertura automática de caixa HOMEshop',
    type: 'abertura',
    payment_method: 'Dinheiro',
    amount: 0,
    paid_at: new Date().toISOString(),
    cash_session_id: created.id
  })

  return created
}

async function getStoreSettings() {
  const user_id = await getUserId()
  const { data } = await supabase.from('store_settings').select('*').eq('user_id', user_id).limit(1).maybeSingle()
  if (data) return data

  const { data: created } = await supabase.from('store_settings').insert({
    user_id,
    store_name: 'Bazar Eletrônicos',
    cnpj: '',
    phone: '',
    address: '',
    theme: 'dark'
  }).select().single()

  return created || { store_name: 'Bazar Eletrônicos', cnpj: '', phone: '', address: '' }
}


// ── Layout de recibo térmico 59mm ──────────────────────────────────────────
const CUPOM_W = 59          // largura do papel (59mm)
const CUPOM_M = 4           // margem lateral
const CUPOM_R = CUPOM_W - CUPOM_M  // x alinhado à direita (55)
const CUPOM_C = CUPOM_W / 2        // centro (29.5)

function cupomFit(doc: any, text: any, maxWidth: number) {
  const str = String(text ?? '')
  if (doc.getTextWidth(str) <= maxWidth) return str
  let out = str
  while (out.length > 0 && doc.getTextWidth(`${out}...`) > maxWidth) out = out.slice(0, -1)
  return out ? `${out}...` : ''
}

function cupomDash(doc: any, y: number) {
  doc.setDrawColor(150, 150, 150)
  doc.setLineDashPattern([1.2, 1.2], 0)
  doc.line(CUPOM_M, y, CUPOM_R, y)
  doc.setLineDashPattern([], 0)
  doc.setDrawColor(0, 0, 0)
}

function renderCupom59(
  doc: any,
  m: {
    loja: string
    logo?: string | null
    titulo: string
    cabecalho: string[]
    detalhes: string[]
    linhas: { nome: string; detalhe?: string; valor?: string }[]
    subtotal: number
    desconto: number
    acrescimo: number
    total: number
    pagamento: string
    valorPago?: number | null
    troco?: number | null
  }
) {
  const lineW = CUPOM_W - CUPOM_M * 2
  let y = 7

  if (m.logo) {
    try {
      const fmt = m.logo.startsWith('data:image/jpeg') || m.logo.startsWith('data:image/jpg') ? 'JPEG' : 'PNG'
      doc.addImage(m.logo, fmt, (CUPOM_W - 24) / 2, y, 24, 14)
      y += 17
    } catch {}
  } else {
    doc.setFont('helvetica', 'bold')
    doc.setFontSize(11)
    doc.text(cupomFit(doc, m.loja, lineW), CUPOM_C, y, { align: 'center' })
    y += 4.8
  }

  doc.setFont('helvetica', 'normal')
  doc.setFontSize(7.5)

  m.cabecalho.forEach((campo) => {
    const quebras = doc.splitTextToSize(String(campo), lineW)
    quebras.forEach((ln: string) => {
      doc.text(ln, CUPOM_C, y, { align: 'center' })
      y += 3.8
    })
  })

  y += 1
  cupomDash(doc, y)
  y += 5

  doc.setFont('helvetica', 'bold')
  doc.setFontSize(8.5)
  doc.text(m.titulo, CUPOM_C, y, { align: 'center' })
  y += 5

  doc.setFont('helvetica', 'normal')
  doc.setFontSize(7.5)
  m.detalhes.forEach((linha) => {
    doc.text(cupomFit(doc, linha, lineW), CUPOM_M, y)
    y += 3.8
  })

  y += 1
  cupomDash(doc, y)
  y += 5

  m.linhas.forEach((item) => {
    doc.setFont('helvetica', 'bold')
    doc.setFontSize(7.5)
    doc.text(cupomFit(doc, item.nome, lineW), CUPOM_M, y)
    y += 3.8
    if (item.detalhe !== undefined || item.valor !== undefined) {
      doc.setFont('helvetica', 'normal')
      doc.setFontSize(7.5)
      if (item.detalhe) doc.text(cupomFit(doc, item.detalhe, lineW / 2), CUPOM_M, y)
      if (item.valor) doc.text(item.valor, CUPOM_R, y, { align: 'right' })
      y += 4.8
    }
  })

  y += 1
  cupomDash(doc, y)
  y += 5

  doc.setFont('helvetica', 'normal')
  doc.setFontSize(7.5)
  doc.text('Subtotal', CUPOM_M, y)
  doc.text(money(m.subtotal), CUPOM_R, y, { align: 'right' })
  y += 3.8
  doc.text('Desconto', CUPOM_M, y)
  doc.text(money(m.desconto), CUPOM_R, y, { align: 'right' })
  y += 3.8
  doc.text('Acréscimo', CUPOM_M, y)
  doc.text(money(m.acrescimo), CUPOM_R, y, { align: 'right' })
  y += 5

  doc.setFont('helvetica', 'bold')
  doc.setFontSize(9.5)
  doc.text('TOTAL', CUPOM_M, y)
  doc.text(money(m.total), CUPOM_R, y, { align: 'right' })
  y += 5

  doc.setFont('helvetica', 'normal')
  doc.setFontSize(7.5)
  doc.text(cupomFit(doc, `Pagamento: ${m.pagamento}`, lineW), CUPOM_M, y)
  y += 4.6

  if (m.valorPago != null) {
    doc.setFont('helvetica', 'normal')
    doc.text('Valor pago', CUPOM_M, y)
    doc.text(money(m.valorPago), CUPOM_R, y, { align: 'right' })
    y += 3.8
    doc.setFont('helvetica', 'bold')
    doc.text('Troco', CUPOM_M, y)
    doc.text(money(m.troco || 0), CUPOM_R, y, { align: 'right' })
    y += 4.8
    doc.setFont('helvetica', 'normal')
  }

  y += 0.2
  cupomDash(doc, y)
  y += 5

  doc.text('Obrigado pela preferência!', CUPOM_C, y, { align: 'center' })
  y += 3.8
  doc.text('Volte sempre.', CUPOM_C, y, { align: 'center' })
  y += 4.5

  doc.setFont('helvetica', 'italic')
  doc.text(`*** ${cupomFit(doc, m.loja, lineW - 10)} ***`, CUPOM_C, y, { align: 'center' })

  return y
}

function gerarCupom59mm({ saleId, settings, items, subtotal, discount, addition, total, payment, valorPago, troco }: any) {
  const linhas = (items || []).map((item: CartItem) => {
    const totalItem = item.quantity * item.unit_price - item.discount
    return {
      nome: item.product.name,
      detalhe: `${item.quantity} x ${money(item.unit_price)}`,
      valor: money(totalItem)
    }
  })

  const modelo = {
    loja: settings.store_name || 'Bazar Eletrônicos',
    logo: null as string | null,
    titulo: 'CUPOM NÃO FISCAL',
    cabecalho: [
      settings.cnpj ? `CNPJ: ${settings.cnpj}` : '',
      settings.address ? String(settings.address) : '',
      settings.phone ? String(settings.phone) : ''
    ].filter(Boolean),
    detalhes: [
      `Venda: ${String(saleId).slice(0, 8)}`,
      `Data: ${new Date().toLocaleString('pt-BR')}`
    ],
    linhas,
    subtotal: Number(subtotal || 0),
    desconto: Number(discount || 0),
    acrescimo: Number(addition || 0),
    total: Number(total || 0),
    pagamento: String(payment || '-'),
    valorPago: valorPago == null ? null : Number(valorPago),
    troco: troco == null ? null : Number(troco)
  }

  // Mede a altura exata numa folha de prova e re-renderiza no tamanho final
  const probe = new jsPDF({ orientation: 'portrait', unit: 'mm', format: [CUPOM_W, 60] })
  const fim = renderCupom59(probe, modelo)
  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: [CUPOM_W, Math.max(90, fim + 6)] })
  renderCupom59(doc, modelo)

  doc.save(`cupom-${String(saleId).slice(0, 8)}.pdf`)
}



function openWhatsappNumber(phone: string, message: string) {
  const raw = String(phone || '').replace(/\D/g, '')
  if (!raw) {
    alert('WhatsApp não informado.')
    return
  }
  const finalPhone = raw.startsWith('55') ? raw : `55${raw}`
  window.open(`https://wa.me/${finalPhone}?text=${encodeURIComponent(message)}`, '_blank')
}

function formatOSNumber(value: number | string | null | undefined) {
  return `OS${String(value || 0).padStart(6, '0')}`
}



async function uploadStoreLogo(file: File) {
  const user_id = await getUserId()
  const ext = file.name.split('.').pop() || 'png'
  const path = `${user_id}/logo-${Date.now()}.${ext}`

  const { error } = await supabase.storage
    .from('logos')
    .upload(path, file, { upsert: true })

  if (error) throw error

  const { data } = supabase.storage.from('logos').getPublicUrl(path)
  return data.publicUrl
}

async function imageUrlToDataUrl(url: string): Promise<string | null> {
  if (!url) return null
  try {
    const res = await fetch(url)
    const blob = await res.blob()
    return await new Promise(resolve => {
      const reader = new FileReader()
      reader.onloadend = () => resolve(String(reader.result))
      reader.onerror = () => resolve(null)
      reader.readAsDataURL(blob)
    })
  } catch {
    return null
  }
}



async function gerarReciboVendaPorId(saleId: string) {
  const settings = await getStoreSettings()

  const { data: sale, error: saleError } = await supabase
    .from('sales')
    .select('*, customers(name, phone)')
    .eq('id', saleId)
    .maybeSingle()

  if (saleError || !sale) {
    alert('Não encontrei a venda para gerar o recibo.')
    return
  }

  const { data: saleItems } = await supabase
    .from('sale_items')
    .select('*, products(name)')
    .eq('sale_id', saleId)

  const items = saleItems || []

  const logo = await imageUrlToDataUrl(settings.logo_url || '')

  const modelo = {
    loja: settings.store_name || 'Bazar Eletrônicos',
    logo,
    titulo: 'RECIBO / CUPOM NÃO FISCAL',
    cabecalho: [
      settings.cnpj ? `CNPJ: ${settings.cnpj}` : '',
      settings.phone ? `Tel: ${settings.phone}` : ''
    ].filter(Boolean),
    detalhes: [
      `Venda: ${String(sale.id).slice(0, 8)}`,
      `Data: ${new Date(sale.created_at).toLocaleString('pt-BR')}`,
      `Cliente: ${sale.customers?.name || 'Não informado'}`
    ],
    linhas: items.map((item: any) => {
      const totalItem = Number(item.total || (Number(item.quantity || 0) * Number(item.unit_price || 0)))
      return {
        nome: String(item.products?.name || 'Produto'),
        detalhe: `${item.quantity} x ${money(item.unit_price)}`,
        valor: money(totalItem)
      }
    }),
    subtotal: Number(sale.subtotal || 0),
    desconto: Number(sale.discount || 0),
    acrescimo: Number(sale.addition || 0),
    total: Number(sale.total || 0),
    pagamento: String(sale.payment_method || '-'),
    valorPago: sale.payment_method === 'Dinheiro' && Number(sale.amount_paid || 0) > 0
      ? Number(sale.amount_paid)
      : null,
    troco: Number(sale.change_amount || 0)
  }

  // Mede a altura exata numa folha de prova e re-renderiza no tamanho final
  const probe = new jsPDF({ orientation: 'portrait', unit: 'mm', format: [CUPOM_W, 60] })
  const fim = renderCupom59(probe, modelo)
  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: [CUPOM_W, Math.max(90, fim + 6)] })
  renderCupom59(doc, modelo)

  doc.save(`recibo-venda-${String(sale.id).slice(0, 8)}.pdf`)
}


function Login() {
  const [email, setEmail] = useState('admin@loja.com')
  const [password, setPassword] = useState('123456')
  const [error, setError] = useState('')

  async function signIn(e: React.FormEvent) {
    e.preventDefault()
    setError('')
    const { error } = await supabase.auth.signInWithPassword({ email, password })
    if (error) setError(error.message)
  }

  return (
    <main className="min-h-screen bg-slate-950 text-white flex items-center justify-center p-4 sm:p-6">
      <form onSubmit={signIn} className="w-full max-w-md rounded-3xl border border-slate-800 bg-slate-900/80 p-5 sm:p-8 shadow-2xl">
        <div className="h-14 w-14 rounded-2xl bg-emerald-500 flex items-center justify-center font-black text-slate-950 text-2xl">B</div>
        <h1 className="mt-6 text-2xl sm:text-3xl font-bold">Bazar Eletrônicos</h1>
        <p className="text-slate-400 mt-2">Cada login acessa sua própria loja.</p>
        <label className="label mt-8">E-mail</label>
        <input className="input" value={email} onChange={e => setEmail(e.target.value)} />
        <label className="label mt-4">Senha</label>
        <input className="input" value={password} onChange={e => setPassword(e.target.value)} type="password" />
        {error && <p className="mt-4 rounded-xl bg-red-500/15 p-3 text-sm text-red-300">{error}</p>}
        <button className="btn mt-6 w-full">Entrar</button>
      </form>
    </main>
  )
}

function Sidebar({
  page,
  setPage,
  collapsed,
  setCollapsed,
  mobileOpen,
  setMobileOpen,
  storeName
}: {
  page: Page
  setPage: (p: Page) => void
  collapsed: boolean
  setCollapsed: (v: boolean) => void
  mobileOpen: boolean
  setMobileOpen: (v: boolean) => void
  storeName: string
}) {
  const items = [
    { id: 'dashboard', label: 'Dashboard', icon: Home },
    { id: 'caixa', label: 'Caixa', icon: Banknote },
    { id: 'pdv', label: 'PDV', icon: ShoppingCart },
    { id: 'ordens', label: 'Ordens de Serviço', icon: ClipboardList },
    { id: 'financeiro', label: 'Financeiro', icon: CalendarCheck },
    { id: 'relatorios', label: 'Relatórios', icon: BarChart3 },
    { id: 'produtos', label: 'Produtos', icon: Package },
    { id: 'clientes', label: 'Clientes', icon: UserRound },
    { id: 'historico_cliente', label: 'Histórico Cliente', icon: UserRound },
    { id: 'romaneios', label: 'Romaneios', icon: FileText },
    { id: 'configuracoes', label: 'Configurações', icon: Settings }
  ] as const

  async function logout() {
    setMobileOpen(false)
    await supabase.auth.signOut()
  }

  function navigate(pageId: Page) {
    setPage(pageId)
    setMobileOpen(false)
  }

  const showLabels = mobileOpen || !collapsed
  const storeInitial = (storeName || 'Loja').trim().charAt(0).toUpperCase() || 'L'

  return (
    <>
      {mobileOpen && (
        <button
          type="button"
          aria-label="Fechar menu"
          className="fixed inset-0 z-40 bg-black/60 backdrop-blur-[1px] lg:hidden"
          onClick={() => setMobileOpen(false)}
        />
      )}

      <aside
        className={`
          fixed inset-y-0 left-0 z-50 flex w-[86vw] max-w-72 -translate-x-full flex-col
          border-r border-slate-800 bg-slate-950 p-4 shadow-2xl transition-all duration-200
          ${mobileOpen ? 'translate-x-0' : ''}
          lg:static lg:z-auto lg:max-w-none lg:translate-x-0 lg:shadow-none
          ${collapsed ? 'lg:w-20' : 'lg:w-72'}
        `}
      >
        <div className="flex items-center justify-between gap-3 px-1 py-3 sm:px-2 sm:py-4">
          <div className="flex min-w-0 items-center gap-3">
            <div className="flex h-11 w-11 shrink-0 items-center justify-center rounded-xl bg-emerald-500 text-2xl font-black text-slate-950">
              {storeInitial}
            </div>

            {showLabels && (
              <div className="min-w-0">
                <strong className="block truncate" title={storeName}>
                  {storeName || 'Minha Loja'}
                </strong>
                
              </div>
            )}
          </div>

          <button
            type="button"
            onClick={() => setMobileOpen(false)}
            className="rounded-xl border border-slate-700 p-2 text-slate-300 hover:bg-slate-900 lg:hidden"
            title="Fechar menu"
          >
            <X size={19} />
          </button>

          <button
            type="button"
            onClick={() => setCollapsed(!collapsed)}
            className="hidden rounded-xl border border-slate-700 p-2 text-slate-300 hover:bg-slate-900 lg:inline-flex"
            title={collapsed ? 'Mostrar menu' : 'Ocultar menu'}
          >
            <Menu size={18} />
          </button>
        </div>

        <nav className="mt-3 flex-1 space-y-1 overflow-y-auto overflow-x-hidden pr-1">
          {items.map(item => {
            const Icon = item.icon
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => navigate(item.id as Page)}
                className={`nav ${collapsed ? 'lg:justify-center lg:px-2' : ''} ${page === item.id ? 'nav-active' : ''}`}
                title={item.label}
              >
                <Icon size={19} className="shrink-0" />
                {showLabels && <span className="truncate">{item.label}</span>}
              </button>
            )
          })}
        </nav>

        <button
          type="button"
          onClick={logout}
          className={`nav mt-3 text-red-300 ${collapsed ? 'lg:justify-center lg:px-2' : ''}`}
          title="Sair"
        >
          <LogOut size={19} className="shrink-0" />
          {showLabels && <span>Sair</span>}
        </button>
      </aside>
    </>
  )
}

function Header({ title, onOpenMenu }: { title: string; onOpenMenu: () => void }) {
  return (
    <header className="sticky top-0 z-30 flex min-h-16 items-center gap-3 border-b border-slate-800 bg-slate-900/95 px-3 py-3 backdrop-blur sm:px-4 lg:px-6">
      <button
        type="button"
        onClick={onOpenMenu}
        className="inline-flex h-11 w-11 shrink-0 items-center justify-center rounded-xl border border-slate-700 text-slate-200 hover:bg-slate-800 lg:hidden"
        aria-label="Abrir menu"
      >
        <Menu size={21} />
      </button>

      <h2 className="min-w-0 truncate text-lg font-bold sm:text-xl">{title}</h2>
    </header>
  )
}

function Card({ title, value, icon: Icon }: { title: string, value: string, icon: any }) {
  return <div className="card flex justify-between items-center"><div><p className="text-slate-400 text-sm">{title}</p><strong className="text-2xl">{value}</strong></div><Icon className="text-emerald-400" /></div>
}

function aggregateProductsSold(saleItems: any[]) {
  const map: any = {}
  saleItems.forEach(item => {
    const id = item.product_id || item.products?.name || 'sem-id'
    if (!map[id]) {
      map[id] = {
        product: item.products?.name || 'Produto',
        code: item.products?.product_code || '',
        quantity: 0,
        total: 0,
        profit: 0
      }
    }
    map[id].quantity += Number(item.quantity || 0)
    map[id].total += Number(item.total || 0)
    map[id].profit += Number(item.profit || 0)
  })
  return Object.values(map) as any[]
}

function Dashboard() {
  const [data, setData] = useState<any>({
    todayRevenue: 0,
    weekRevenue: 0,
    monthRevenue: 0,
    ticket: 0,
    top: [],
    bottom: [],
    serviceOrders: 0,
    serviceOrdersPending: 0,
    stockUnits: 0,
    stockProductCount: 0,
    stockCostValue: 0,
    stockSaleValue: 0
  })

  async function load() {
    const user_id = await getUserId()
    const monthStart = firstDayOfMonth()
    const monthEnd = `${lastDayOfMonth()}T23:59:59`
    const { data: sales } = await supabase
      .from('sales')
      .select('*')
      .eq('user_id', user_id)
      .gte('created_at', `${monthStart}T00:00:00`)
      .lte('created_at', monthEnd)

    const validSales = (sales || []).filter(s => s.status !== 'cancelada')
    const saleIds = validSales.map(s => s.id)

    let items: any[] = []
    if (saleIds.length) {
      const { data: saleItems } = await supabase
        .from('sale_items')
        .select('*, products(name, product_code)')
        .eq('user_id', user_id)
        .in('sale_id', saleIds)
      items = saleItems || []
    }

    const { data: inventoryProducts } = await supabase
      .from('products')
      .select('stock, cost_price, sale_price')
      .eq('user_id', user_id)
      .eq('is_active', true)

    const inventory = inventoryProducts || []
    const stockUnits = inventory.reduce((sum, product) => sum + Number(product.stock || 0), 0)
    const stockProductCount = inventory.filter(product => Number(product.stock || 0) > 0).length
    const stockCostValue = inventory.reduce((sum, product) => sum + Number(product.stock || 0) * Number(product.cost_price || 0), 0)
    const stockSaleValue = inventory.reduce((sum, product) => sum + Number(product.stock || 0) * Number(product.sale_price || 0), 0)

    const { data: financeEntries } = await supabase
      .from('financial_entries')
      .select('amount, type, paid_at')
      .eq('user_id', user_id)
      .eq('type', 'entrada')
      .not('paid_at', 'is', null)

    const paidEntries = financeEntries || []
    const todayRevenue = paidEntries
      .filter(entry => String(entry.paid_at).slice(0, 10) === today())
      .reduce((sum, entry) => sum + Number(entry.amount || 0), 0)

    const weekRevenue = paidEntries
      .filter(entry => String(entry.paid_at).slice(0, 10) >= dateDaysAgo(6))
      .reduce((sum, entry) => sum + Number(entry.amount || 0), 0)

    const monthRevenue = paidEntries
      .filter(entry => String(entry.paid_at).slice(0, 7) === currentMonth())
      .reduce((sum, entry) => sum + Number(entry.amount || 0), 0)

    const { data: serviceOrdersData } = await supabase
      .from('service_orders')
      .select('id, total, payment_status, paid_at, order_date')
      .eq('user_id', user_id)
      .gte('order_date', monthStart)
      .lte('order_date', lastDayOfMonth())

    const paidServiceOrders = (serviceOrdersData || []).filter(order => order.payment_status === 'pago')
    const serviceOrdersPending = (serviceOrdersData || [])
      .filter(order => order.payment_status !== 'pago')
      .reduce((sum, order) => sum + Number(order.total || 0), 0)

    let orderItems: any[] = []
    if (paidServiceOrders.length) {
      const { data: orderItemsData } = await supabase
        .from('service_order_items')
        .select('product_id, quantity, total, products(name, product_code)')
        .eq('user_id', user_id)
        .in('service_order_id', paidServiceOrders.map(order => order.id))
      orderItems = (orderItemsData || []).map(item => ({ ...item, profit: 0 }))
    }

    const ticketCount = validSales.length + paidServiceOrders.length
    const ticket = ticketCount ? monthRevenue / ticketCount : 0

    const sold = aggregateProductsSold([...items, ...orderItems])
    const top = [...sold].sort((a, b) => b.quantity - a.quantity).slice(0, 3)
    const bottom = [...sold].sort((a, b) => a.quantity - b.quantity).slice(0, 3)

    setData({
      todayRevenue,
      weekRevenue,
      monthRevenue,
      ticket,
      top,
      bottom,
      serviceOrders: (serviceOrdersData || []).length,
      serviceOrdersPending,
      stockUnits,
      stockProductCount,
      stockCostValue,
      stockSaleValue
    })
  }

  useEffect(() => { load() }, [])

  return (
    <div className="space-y-4">
      <div className="grid md:grid-cols-3 xl:grid-cols-3 gap-4">
        <Card title="Faturamento do dia" value={money(data.todayRevenue)} icon={Receipt} />
        <Card title="Últimos 7 dias" value={money(data.weekRevenue)} icon={BarChart3} />
        <Card title="Faturamento do mês" value={money(data.monthRevenue)} icon={Banknote} />
        <Card title="Ticket médio" value={money(data.ticket)} icon={ShoppingCart} />
        <Card title="Ordens no mês" value={String(data.serviceOrders)} icon={ClipboardList} />
        <Card title="Ordens a receber" value={money(data.serviceOrdersPending)} icon={CalendarCheck} />
        <Card title="Unidades em estoque" value={String(data.stockUnits)} icon={Package} />
        <Card title="Produtos com estoque" value={String(data.stockProductCount)} icon={Package} />
        <Card title="Valor da mercadoria (custo)" value={money(data.stockCostValue)} icon={Banknote} />
        <Card title="Venda potencial total" value={money(data.stockSaleValue)} icon={ShoppingCart} />
      </div>

      <div className="grid xl:grid-cols-2 gap-4">
        <section className="panel">
          <h3>Top 3 produtos mais vendidos</h3>
          <table className="w-full text-sm">
            <thead><tr><th>Produto</th><th>Quantidade</th><th>Total</th></tr></thead>
            <tbody>
              {data.top.map((p: any) => <tr key={p.product}><td>{p.product}</td><td>{p.quantity}</td><td>{money(p.total)}</td></tr>)}
              {!data.top.length && <tr><td colSpan={3} className="text-slate-500">Sem vendas no mês.</td></tr>}
            </tbody>
          </table>
        </section>

        <section className="panel">
          <h3>Top 3 produtos menos vendidos</h3>
          <table className="w-full text-sm">
            <thead><tr><th>Produto</th><th>Quantidade</th><th>Total</th></tr></thead>
            <tbody>
              {data.bottom.map((p: any) => <tr key={p.product}><td>{p.product}</td><td>{p.quantity}</td><td>{money(p.total)}</td></tr>)}
              {!data.bottom.length && <tr><td colSpan={3} className="text-slate-500">Sem vendas no mês.</td></tr>}
            </tbody>
          </table>
        </section>
      </div>
    </div>
  )
}


function CashPage() {
  const [session, setSession] = useState<any>(null)
  const [openingAmount, setOpeningAmount] = useState('')
  const [closingAmount, setClosingAmount] = useState('')
  const [entries, setEntries] = useState<any[]>([])
  const [month, setMonth] = useState(currentMonth())
  const [message, setMessage] = useState('')
  const [homeShopAccount, setHomeShopAccount] = useState<boolean | null>(null)

  async function load() {
    const user_id = await getUserId()

    const isHomeShop = await isHomeShopAccount(user_id)
    setHomeShopAccount(isHomeShop)

    const opened = await getOpenCashSession(user_id)
    setSession(opened)

    const start = `${month}-01`
    const endDate = new Date(Number(month.slice(0, 4)), Number(month.slice(5, 7)), 0).toISOString().slice(0, 10)

    const { data } = await supabase
      .from('financial_entries')
      .select('*')
      .eq('user_id', user_id)
      .gte('created_at', `${start}T00:00:00`)
      .lte('created_at', `${endDate}T23:59:59`)
      .order('created_at', { ascending: false })

    setEntries(data || [])
  }

  useEffect(() => { load() }, [month])

  const entradaTypes = ['entrada', 'suprimento', 'abertura']
  const saidaTypes = ['saida', 'sangria', 'pagar', 'cancelada']

  const entradas = entries
    .filter(e => entradaTypes.includes(e.type))
    .reduce((a, e) => a + Number(e.amount || 0), 0)

  const saidas = entries
    .filter(e => saidaTypes.includes(e.type))
    .reduce((a, e) => a + Number(e.amount || 0), 0)

  const expected = Number(session?.opening_amount || 0) + entradas - saidas
  const difference = closingAmount === '' ? 0 : Number(closingAmount || 0) - expected

  async function openCash() {
    const user_id = await getUserId()
    if (await isHomeShopAccount(user_id)) {
      const opened = await getOpenCashSession(user_id)
      setSession(opened)
      setMessage('O caixa da HOMEshop permanece aberto automaticamente.')
      return
    }
    const value = Number(openingAmount || 0)

    const { data, error } = await supabase
      .from('cash_sessions')
      .insert({
        user_id,
        opened_at: new Date().toISOString(),
        opening_amount: value,
        status: 'aberto'
      })
      .select()
      .single()

    if (error || !data) {
      setMessage(error?.message || 'Erro ao abrir caixa.')
      return
    }

    await supabase.from('financial_entries').insert({
      user_id,
      description: 'Abertura de caixa',
      type: 'abertura',
      payment_method: 'Dinheiro',
      amount: value,
      paid_at: new Date().toISOString(),
      cash_session_id: data.id
    })

    setOpeningAmount('')
    setMessage('Caixa aberto com sucesso.')
    await load()
  }

  async function closeCash() {
    if (!session) return

    const user_id = await getUserId()
    if (await isHomeShopAccount(user_id)) {
      setMessage('O caixa da HOMEshop é permanente e não pode ser fechado.')
      return
    }
    const value = Number(closingAmount || 0)
    const diff = value - expected

    await supabase
      .from('cash_sessions')
      .update({
        closed_at: new Date().toISOString(),
        closing_amount: value,
        expected_amount: expected,
        difference: diff,
        status: 'fechado'
      })
      .eq('id', session.id)
      .eq('user_id', user_id)

    await supabase.from('financial_entries').insert({
      user_id,
      description: 'Fechamento de caixa',
      type: 'fechamento',
      payment_method: 'Dinheiro',
      amount: value,
      paid_at: new Date().toISOString(),
      cash_session_id: session.id
    })

    setClosingAmount('')
    setMessage('Caixa fechado com sucesso.')
    await load()
  }

  async function quickEntry(type: 'sangria' | 'suprimento') {
    if (!session) {
      setMessage('Abra o caixa antes.')
      return
    }

    const value = Number(prompt(type === 'sangria' ? 'Valor da sangria:' : 'Valor do suprimento:') || 0)
    if (!value) return

    const user_id = await getUserId()

    await supabase.from('financial_entries').insert({
      user_id,
      description: type === 'sangria' ? 'Sangria de caixa' : 'Suprimento de caixa',
      type,
      payment_method: 'Dinheiro',
      amount: value,
      paid_at: new Date().toISOString(),
      cash_session_id: session.id
    })

    setMessage(type === 'sangria' ? 'Sangria registrada.' : 'Suprimento registrado.')
    await load()
  }

  return (
    <div className="space-y-4">
      <div className="grid md:grid-cols-5 gap-4">
        <Card title="Status" value={session ? 'Aberto' : 'Fechado'} icon={Banknote} />
        <Card title="Valor inicial" value={money(Number(session?.opening_amount || 0))} icon={Banknote} />
        <Card title="Entradas" value={money(entradas)} icon={Receipt} />
        <Card title="Saídas" value={money(saidas)} icon={CalendarCheck} />
        <Card title="Valor esperado" value={money(expected)} icon={BarChart3} />
      </div>

      {homeShopAccount ? (
        <section className="panel">
          <h3>Caixa permanente</h3>
          <p className="mini mt-2">O caixa da HOMEshop permanece aberto automaticamente. Não é necessário abrir ou fechar o caixa.</p>
          <div className="grid md:grid-cols-3 gap-3 mt-4">
            <button className="btn2" onClick={() => quickEntry('sangria')}>Sangria</button>
            <button className="btn2" onClick={() => quickEntry('suprimento')}>Suprimento</button>
          </div>
        </section>
      ) : homeShopAccount === false ? (
        <section className="panel">
          <h3>{session ? 'Fechamento de caixa' : 'Abertura de caixa'}</h3>

          {!session && (
            <div className="grid md:grid-cols-3 gap-3">
              <div>
                <label className="label">Valor inicial em dinheiro</label>
                <input
                  className="input"
                  type="number"
                  step="0.01"
                  placeholder="Ex: 100.00"
                  value={openingAmount}
                  onChange={e => setOpeningAmount(e.target.value)}
                />
              </div>
              <button className="btn self-end" onClick={openCash}>Abrir caixa</button>
            </div>
          )}

          {session && (
            <div className="grid md:grid-cols-5 gap-3">
              <div>
                <label className="label">Valor contado no caixa</label>
                <input
                  className="input"
                  type="number"
                  step="0.01"
                  placeholder="Ex: 400.00"
                  value={closingAmount}
                  onChange={e => setClosingAmount(e.target.value)}
                />
              </div>

              <div className="mini">
                Diferença<br/>
                <b className={difference < 0 ? 'text-red-300' : 'text-emerald-300'}>
                  {money(difference)}
                </b>
              </div>

              <button className="btn self-end" onClick={closeCash}>Fechar caixa</button>
              <button className="btn2 self-end" onClick={() => quickEntry('sangria')}>Sangria</button>
              <button className="btn2 self-end" onClick={() => quickEntry('suprimento')}>Suprimento</button>
            </div>
          )}

          {message && <p className="mt-4 mini">{message}</p>}
        </section>
      ) : null}

      <section className="panel">
        <h3>Fluxo de caixa</h3>
        <div className="mb-4 w-64">
          <label className="label">Filtrar mês</label>
          <input className="input" type="month" value={month} onChange={e => setMonth(e.target.value)} />
        </div>

        <table className="w-full text-sm">
          <thead>
            <tr>
              <th>Data</th>
              <th>Descrição</th>
              <th>Tipo</th>
              <th>Forma</th>
              <th>Valor</th>
              <th>Ações</th>
            </tr>
          </thead>
          <tbody>
            {entries.map(e => (
              <tr key={e.id}>
                <td>{new Date(e.created_at).toLocaleString('pt-BR')}</td>
                <td>{e.description}</td>
                <td>{e.type}</td>
                <td>{e.payment_method}</td>
                <td>{money(e.amount)}</td>
                <td>
                  {e.sale_id ? (
                    <button className="btn2" onClick={() => gerarReciboVendaPorId(e.sale_id)}>Baixar recibo</button>
                  ) : (
                    <span className="text-slate-500">-</span>
                  )}
                </td>
              </tr>
            ))}
            {!entries.length && <tr><td colSpan={5} className="text-slate-500">Nenhum lançamento no período.</td></tr>}
          </tbody>
        </table>
      </section>
    </div>
  )
}



function FinancePage() {
  const [month, setMonth] = useState(currentMonth())
  const [entries, setEntries] = useState<any[]>([])
  const [editingId, setEditingId] = useState<string | null>(null)
  const [message, setMessage] = useState('')
  const [form, setForm] = useState<any>({
    description: '',
    type: 'entrada',
    payment_method: 'Dinheiro',
    amount: '',
    due_date: '',
    paid_at: ''
  })

  async function load() {
    const user_id = await getUserId()
    const { data, error } = await supabase
      .from('financial_entries')
      .select('*, customers(name), suppliers(name)')
      .eq('user_id', user_id)
      .order('created_at', { ascending: false })

    if (error) setMessage(error.message)
    setEntries(data || [])
  }

  useEffect(() => { load() }, [])

  const monthEntries = entries.filter(e => String(e.created_at || '').slice(0, 7) === month)

  const entradaTypes = ['entrada', 'suprimento', 'abertura']
  const saidaTypes = ['saida', 'sangria', 'pagar', 'cancelada']

  const saldoAtual =
    entries.filter(e => e.paid_at && entradaTypes.includes(e.type)).reduce((a, e) => a + Number(e.amount || 0), 0)
    - entries.filter(e => e.paid_at && saidaTypes.includes(e.type)).reduce((a, e) => a + Number(e.amount || 0), 0)

  const aReceber = entries.filter(e => e.type === 'receber' && !e.paid_at).reduce((a, e) => a + Number(e.amount || 0), 0)
  const aPagar = entries.filter(e => e.type === 'pagar' && !e.paid_at).reduce((a, e) => a + Number(e.amount || 0), 0)
  const saldoPrevisto = saldoAtual + aReceber - aPagar

  const days = Array.from({ length: new Date(Number(month.slice(0,4)), Number(month.slice(5,7)), 0).getDate() }, (_, i) => {
    const day = String(i + 1).padStart(2, '0')
    const date = `${month}-${day}`
    const entradas = monthEntries.filter(e => String(e.created_at).slice(0, 10) === date && entradaTypes.includes(e.type)).reduce((a, e) => a + Number(e.amount || 0), 0)
    const saidas = monthEntries.filter(e => String(e.created_at).slice(0, 10) === date && saidaTypes.includes(e.type)).reduce((a, e) => a + Number(e.amount || 0), 0)
    return { date, day, entradas, saidas }
  })

  const maxBar = Math.max(1, ...days.map(d => Math.max(d.entradas, d.saidas)))

  async function save(e: React.FormEvent) {
    e.preventDefault()
    const user_id = await getUserId()

    const payload: any = {
      user_id,
      description: form.description,
      type: form.type,
      payment_method: form.payment_method,
      amount: Number(form.amount || 0),
      due_date: form.due_date || null,
      paid_at: form.paid_at ? new Date(form.paid_at).toISOString() : null
    }

    if (editingId) {
      const { error } = await supabase
        .from('financial_entries')
        .update(payload)
        .eq('id', editingId)
        .eq('user_id', user_id)

      if (error) return setMessage(error.message)
      setMessage('Lançamento financeiro alterado com sucesso.')
    } else {
      const { error } = await supabase
        .from('financial_entries')
        .insert(payload)

      if (error) return setMessage(error.message)
      setMessage('Lançamento financeiro adicionado com sucesso.')
    }

    setEditingId(null)
    setForm({ description: '', type: 'entrada', payment_method: 'Dinheiro', amount: '', due_date: '', paid_at: '' })
    await load()
  }

  function edit(entry: any) {
    setEditingId(entry.id)
    setForm({
      description: entry.description || '',
      type: entry.type || 'entrada',
      payment_method: entry.payment_method || 'Dinheiro',
      amount: String(entry.amount || ''),
      due_date: entry.due_date || '',
      paid_at: entry.paid_at ? String(entry.paid_at).slice(0, 10) : ''
    })
    window.scrollTo({ top: 0, behavior: 'smooth' })
  }

  async function remove(entry: any) {
    if (!confirm('Deseja excluir este lançamento financeiro?')) return

    const user_id = await getUserId()
    const { error } = await supabase
      .from('financial_entries')
      .delete()
      .eq('id', entry.id)
      .eq('user_id', user_id)

    if (error) return setMessage(error.message)
    setMessage('Lançamento financeiro excluído.')
    await load()
  }

  async function pay(entry: any) {
    const user_id = await getUserId()
    await supabase
      .from('financial_entries')
      .update({ paid_at: new Date().toISOString() })
      .eq('id', entry.id)
      .eq('user_id', user_id)

    await load()
  }

  function cancelEdit() {
    setEditingId(null)
    setForm({ description: '', type: 'entrada', payment_method: 'Dinheiro', amount: '', due_date: '', paid_at: '' })
    setMessage('')
  }

  return (
    <div className="space-y-4">
      <div className="grid md:grid-cols-4 gap-4">
        <Card title="Saldo atual" value={money(saldoAtual)} icon={Banknote} />
        <Card title="A receber" value={money(aReceber)} icon={Receipt} />
        <Card title="A pagar" value={money(aPagar)} icon={CalendarCheck} />
        <Card title="Saldo previsto" value={money(saldoPrevisto)} icon={BarChart3} />
      </div>

      <form onSubmit={save} className="panel">
        <div className="flex items-center justify-between gap-3 mb-4">
          <h3>{editingId ? 'Alterar lançamento financeiro' : 'Adicionar lançamento financeiro'}</h3>
          {editingId && <button type="button" className="btn2" onClick={cancelEdit}>Cancelar edição</button>}
        </div>

        <div className="grid md:grid-cols-6 gap-3">
          <div className="md:col-span-2">
            <label className="label">Descrição</label>
            <input className="input" placeholder="Ex: Pagamento fornecedor" value={form.description} onChange={e => setForm({ ...form, description: e.target.value })} required />
          </div>

          <div>
            <label className="label">Tipo</label>
            <select className="input" value={form.type} onChange={e => setForm({ ...form, type: e.target.value })}>
              <option value="entrada">Entrada</option>
              <option value="saida">Saída</option>
              <option value="receber">A receber</option>
              <option value="pagar">A pagar</option>
              <option value="sangria">Sangria</option>
              <option value="suprimento">Suprimento</option>
            </select>
          </div>

          <div>
            <label className="label">Forma</label>
            <select className="input" value={form.payment_method} onChange={e => setForm({ ...form, payment_method: e.target.value })}>
              <option>Dinheiro</option>
              <option>Pix</option>
              <option>Cartão débito</option>
              <option>Cartão crédito</option>
              <option>Fiado</option>
              <option>Boleto</option>
            </select>
          </div>

          <div>
            <label className="label">Valor</label>
            <input className="input" type="number" step="0.01" placeholder="Ex: 100.00" value={form.amount} onChange={e => setForm({ ...form, amount: e.target.value })} required />
          </div>

          <div>
            <label className="label">Vencimento</label>
            <input className="input" type="date" value={form.due_date} onChange={e => setForm({ ...form, due_date: e.target.value })} />
          </div>

          <div>
            <label className="label">Data de pagamento</label>
            <input className="input" type="date" value={form.paid_at} onChange={e => setForm({ ...form, paid_at: e.target.value })} />
          </div>
        </div>

        <button className="btn mt-4">{editingId ? 'Salvar alterações' : 'Adicionar lançamento'}</button>
        {message && <p className="mini mt-4">{message}</p>}
      </form>

      <section className="panel">
        <h3>Gráfico de Fluxo de Caixa</h3>
        <div className="mb-4 w-64">
          <label className="label">Mês</label>
          <input className="input" type="month" value={month} onChange={e => setMonth(e.target.value)} />
        </div>

        <div className="space-y-3">
          {days.map(d => (
            <div key={d.date} className="grid grid-cols-12 gap-2 items-center text-xs">
              <div className="col-span-1 text-slate-400">{d.day}</div>
              <div className="col-span-5 bg-slate-800 rounded-md h-4">
                <div className="bar-in h-4" style={{ width: `${(d.entradas / maxBar) * 100}%` }} />
              </div>
              <div className="col-span-2 text-emerald-300">{money(d.entradas)}</div>
              <div className="col-span-3 bg-slate-800 rounded-md h-4">
                <div className="bar-out h-4" style={{ width: `${(d.saidas / maxBar) * 100}%` }} />
              </div>
              <div className="col-span-1 text-red-300">{money(d.saidas)}</div>
            </div>
          ))}
        </div>
      </section>

      <section className="panel">
        <h3>Consultar lançamentos financeiros</h3>
        <div className="overflow-auto">
          <table className="w-full text-sm">
            <thead>
              <tr>
                <th>Data</th>
                <th>Descrição</th>
                <th>Tipo</th>
                <th>Forma</th>
                <th>Cliente/Fornecedor</th>
                <th>Valor</th>
                <th>Status</th>
                <th>Ações</th>
              </tr>
            </thead>
            <tbody>
              {monthEntries.map(e => (
                <tr key={e.id}>
                  <td>{new Date(e.created_at).toLocaleString('pt-BR')}</td>
                  <td>{e.description}</td>
                  <td>{e.type}</td>
                  <td>{e.payment_method || '-'}</td>
                  <td>{e.customers?.name || e.suppliers?.name || '-'}</td>
                  <td>{money(e.amount)}</td>
                  <td>{e.paid_at ? <span className="tag-green">Pago</span> : <span className="tag-yellow">Aberto</span>}</td>
                  <td className="space-x-2 whitespace-nowrap">
                    {!e.paid_at && <button className="btn2" onClick={() => pay(e)}>Baixar</button>}
                    <button className="btn2" onClick={() => edit(e)}>Alterar</button>
                    <button className="btn-danger" onClick={() => remove(e)}>Excluir</button>
                  </td>
                </tr>
              ))}
              {!monthEntries.length && <tr><td colSpan={8} className="text-slate-500">Nenhum lançamento no mês.</td></tr>}
            </tbody>
          </table>
        </div>
      </section>
    </div>
  )
}

function ReportsPage() {
  const [month, setMonth] = useState(currentMonth())
  const [sales, setSales] = useState<any[]>([])
  const [items, setItems] = useState<any[]>([])
  const [products, setProducts] = useState<any[]>([])
  const [financial, setFinancial] = useState<any[]>([])
  const [settings, setSettings] = useState<any>({})

  async function load() {
    const user_id = await getUserId()
    setSettings(await getStoreSettings())
    const start = `${firstDayOfMonth(month)}T00:00:00`
    const end = `${lastDayOfMonth(month)}T23:59:59`

    const { data: salesData } = await supabase.from('sales').select('*, customers(name)').eq('user_id', user_id).gte('created_at', start).lte('created_at', end).order('created_at', { ascending: false })
    const saleIds = (salesData || []).map(s => s.id)

    let saleItems: any[] = []
    if (saleIds.length) {
      const { data } = await supabase.from('sale_items').select('*, products(name, product_code, barcode)').eq('user_id', user_id).in('sale_id', saleIds)
      saleItems = data || []
    }

    const { data: productsData } = await supabase.from('products').select('*').eq('user_id', user_id).order('name')
    const { data: financialData } = await supabase.from('financial_entries').select('*, customers(name), suppliers(name)').eq('user_id', user_id).gte('created_at', start).lte('created_at', end).order('created_at', { ascending: false })

    setSales(salesData || [])
    setItems(saleItems)
    setProducts(productsData || [])
    setFinancial(financialData || [])
  }

  useEffect(() => { load() }, [])

  const validSales = sales.filter(s => s.status !== 'cancelada')
  const total = validSales.reduce((a, s) => a + Number(s.total || 0), 0)
  const profit = validSales.reduce((a, s) => a + Number(s.profit || 0), 0)
  const ticket = validSales.length ? total / validSales.length : 0
  const productsSold = aggregateProductsSold(items).sort((a: any, b: any) => b.quantity - a.quantity)
  const activeProducts = products.filter(p => p.is_active !== false)
  const lowStock = activeProducts.filter(p => Number(p.stock || 0) <= Number(p.min_stock || 0))
  const stockCostValue = activeProducts.reduce((sum, p) => sum + Number(p.stock || 0) * Number(p.cost_price || 0), 0)
  const stockSaleValue = activeProducts.reduce((sum, p) => sum + Number(p.stock || 0) * Number(p.sale_price || 0), 0)
  const fiado = financial.filter(f => f.type === 'receber' && !f.paid_at)
  const vendedores = Object.values(validSales.reduce((acc: any, sale: any) => {
    const seller = sale.seller_name || sale.employee_name || 'Sem vendedor'
    if (!acc[seller]) acc[seller] = { vendedor: seller, quantidade: 0, total: 0, lucro: 0, ticket: 0 }
    acc[seller].quantidade += 1
    acc[seller].total += Number(sale.total || 0)
    acc[seller].lucro += Number(sale.profit || 0)
    acc[seller].ticket = acc[seller].total / acc[seller].quantidade
    return acc
  }, {})) as any[]

  const clientes = Object.values(validSales.reduce((acc: any, sale: any) => {
    const client = sale.customers?.name || 'Cliente não informado'
    if (!acc[client]) acc[client] = { cliente: client, compras: 0, total: 0, ultima_compra: '' }
    acc[client].compras += 1
    acc[client].total += Number(sale.total || 0)
    acc[client].ultima_compra = brDate(sale.created_at)
    return acc
  }, {})) as any[]

  function exportPDF() {
    const doc = new jsPDF()
    let y = 14
    const pageW = doc.internal.pageSize.getWidth()

    doc.setFillColor(15, 23, 42)
    doc.rect(0, 0, pageW, 30, 'F')
    doc.setTextColor(255, 255, 255)
    doc.setFont('helvetica', 'bold')
    doc.setFontSize(18)
    doc.text(settings.store_name || 'Bazar Eletrônicos', 14, 13)
    doc.setFontSize(9)
    doc.setFont('helvetica', 'normal')
    doc.text(`CNPJ: ${settings.cnpj || '-'}`, 14, 20)
    doc.text(`Tel: ${settings.phone || '-'} | ${settings.address || '-'}`, 14, 25)

    y = 42
    doc.setTextColor(15, 23, 42)
    doc.setFont('helvetica', 'bold')
    doc.setFontSize(16)
    doc.text('Relatório Gerencial Mensal', 14, y)
    y += 7
    doc.setFontSize(10)
    doc.setFont('helvetica', 'normal')
    doc.text(`Período: ${firstDayOfMonth(month)} até ${lastDayOfMonth(month)}`, 14, y)
    y += 10

    const cards = [
      ['Faturamento', money(total)],
      ['Lucro', money(profit)],
      ['Qtd. vendas', String(validSales.length)],
      ['Ticket médio', money(ticket)],
      ['Estoque a custo', money(stockCostValue)],
      ['Estoque a preço de venda', money(stockSaleValue)]
    ]

    cards.forEach((c, i) => {
      const x = 14 + (i % 2) * 92
      const yy = y + Math.floor(i / 2) * 18
      doc.setDrawColor(220)
      doc.roundedRect(x, yy, 84, 14, 2, 2)
      doc.setFont('helvetica', 'bold')
      doc.text(c[0], x + 3, yy + 5)
      doc.setFont('helvetica', 'normal')
      doc.text(c[1], x + 3, yy + 11)
    })
    y += 60

    doc.setFont('helvetica', 'bold')
    doc.setFontSize(12)
    doc.text('Top Produtos Mais Vendidos', 14, y)
    y += 7
    doc.setFont('helvetica', 'normal')
    doc.setFontSize(9)
    productsSold.slice(0, 10).forEach((p: any, i) => {
      doc.text(`${i + 1}. ${p.product}`, 14, y)
      doc.text(`${p.quantity} un`, 120, y)
      doc.text(money(p.total), 160, y)
      y += 6
    })

    y += 5
    doc.setFont('helvetica', 'bold')
    doc.setFontSize(12)
    doc.text('Estoque Baixo', 14, y)
    y += 7
    doc.setFont('helvetica', 'normal')
    doc.setFontSize(9)
    lowStock.slice(0, 8).forEach((p: any, i) => {
      doc.text(`${i + 1}. ${p.name}`, 14, y)
      doc.text(`Atual: ${p.stock}`, 120, y)
      doc.text(`Mínimo: ${p.min_stock}`, 150, y)
      y += 6
    })

    y += 5
    doc.setFont('helvetica', 'bold')
    doc.setFontSize(12)
    doc.text('Fiado em Aberto', 14, y)
    y += 7
    doc.setFont('helvetica', 'normal')
    doc.setFontSize(9)
    fiado.slice(0, 8).forEach((f: any, i) => {
      doc.text(`${i + 1}. ${f.customers?.name || 'Cliente'}`, 14, y)
      doc.text(money(f.amount), 160, y)
      y += 6
    })

    doc.setFontSize(8)
    doc.setTextColor(100)
    doc.text(`Gerado em ${new Date().toLocaleString('pt-BR')}`, 14, 287)
    doc.text('Sistema ERP Bazar Eletrônicos', 140, 287)

    doc.save(`Relatorio_${month}.pdf`)
  }

  function exportExcel() {
    const vendas = validSales.map(s => ({
      'Data': new Date(s.created_at).toLocaleString('pt-BR'),
      'Cliente': s.customers?.name || 'Cliente não informado',
      'Forma de Pagamento': s.payment_method || '-',
      'Status': s.status || '-',
      'Subtotal': Number(s.subtotal || 0),
      'Desconto': Number(s.discount || 0),
      'Acréscimo': Number(s.addition || 0),
      'Total da Venda': Number(s.total || 0),
      'Lucro': Number(s.profit || 0),
      'Vendedor': s.seller_name || s.employee_name || 'Sem vendedor'
    }))

    const produtos = productsSold.map((p: any) => ({
      'Produto': p.product,
      'Código': p.code || '-',
      'Quantidade Vendida': p.quantity,
      'Faturamento': Number(p.total || 0),
      'Lucro': Number(p.profit || 0)
    }))

    const estoque = lowStock.map(p => ({
      'Produto': p.name,
      'Código': p.product_code || '-',
      'Código de Barras': p.barcode || '-',
      'Estoque Atual': Number(p.stock || 0),
      'Estoque Mínimo': Number(p.min_stock || 0),
      'Valor de Venda': Number(p.sale_price || 0)
    }))

    const estoqueGeral = activeProducts.map(p => ({
      'Produto': p.name,
      'Código': p.product_code || '-',
      'Status': p.is_active === false ? 'Inativo' : 'Ativo',
      'Quantidade em Estoque': Number(p.stock || 0),
      'Custo Unitário': Number(p.cost_price || 0),
      'Valor Total a Custo': Number(p.stock || 0) * Number(p.cost_price || 0),
      'Preço Unitário de Venda': Number(p.sale_price || 0),
      'Valor Total a Preço de Venda': Number(p.stock || 0) * Number(p.sale_price || 0)
    }))

    const fiadoSheet = fiado.map(f => ({
      'Cliente': f.customers?.name || 'Cliente não informado',
      'Descrição': f.description,
      'Vencimento': f.due_date ? brDate(f.due_date) : '-',
      'Valor': Number(f.amount || 0),
      'Situação': f.paid_at ? 'Pago' : 'Em aberto'
    }))

    const vendedoresSheet = vendedores.map(v => ({
      'Vendedor': v.vendedor,
      'Quantidade de Vendas': v.quantidade,
      'Total Vendido': Number(v.total || 0),
      'Lucro': Number(v.lucro || 0),
      'Ticket Médio': Number(v.ticket || 0)
    }))

    const clientesSheet = clientes.map(c => ({
      'Cliente': c.cliente,
      'Quantidade de Compras': c.compras,
      'Total Gasto': Number(c.total || 0),
      'Última Compra': c.ultima_compra
    }))

    const resumo = [{
      'Período': `${firstDayOfMonth(month)} até ${lastDayOfMonth(month)}`,
      'Faturamento': total,
      'Lucro': profit,
      'Quantidade de Vendas': validSales.length,
      'Ticket Médio': ticket,
      'Fiado em Aberto': fiado.reduce((a, f) => a + Number(f.amount || 0), 0),
      'Estoque a Custo': stockCostValue,
      'Estoque a Preço de Venda': stockSaleValue
    }]

    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(resumo), 'Resumo')
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(vendas), 'Vendas')
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(produtos), 'Produtos Vendidos')
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(estoque), 'Estoque Baixo')
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(estoqueGeral), 'Estoque Geral')
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(fiadoSheet), 'Fiado')
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(vendedoresSheet), 'Vendedores')
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(clientesSheet), 'Clientes')

    XLSX.writeFile(wb, `Relatorio_${month}.xlsx`)
  }

  return (
    <div className="space-y-4">
      <section className="panel">
        <h3>Relatório mensal profissional</h3>
        <div className="grid md:grid-cols-4 gap-3">
          <div>
            <label className="label">Mês do relatório</label>
            <input className="input" type="month" value={month} onChange={e => setMonth(e.target.value)} />
          </div>
          <button className="btn self-end" onClick={load}>Atualizar</button>
          <button className="btn2 self-end flex items-center justify-center gap-2" onClick={exportPDF}><Download size={16}/> PDF profissional</button>
          <button className="btn2 self-end" onClick={exportExcel}>Excel traduzido</button>
        </div>
      </section>

      <div className="grid md:grid-cols-3 xl:grid-cols-7 gap-4">
        <Card title="Faturamento" value={money(total)} icon={Receipt} />
        <Card title="Lucro" value={money(profit)} icon={Banknote} />
        <Card title="Qtd. vendas" value={String(validSales.length)} icon={ShoppingCart} />
        <Card title="Ticket médio" value={money(ticket)} icon={BarChart3} />
        <Card title="Fiado aberto" value={money(fiado.reduce((a, f) => a + Number(f.amount || 0), 0))} icon={CalendarCheck} />
        <Card title="Estoque a custo" value={money(stockCostValue)} icon={Package} />
        <Card title="Estoque a preço de venda" value={money(stockSaleValue)} icon={Banknote} />
      </div>

      <div className="grid xl:grid-cols-2 gap-4">
        <section className="panel">
          <h3>Produtos mais vendidos</h3>
          <table className="w-full text-sm">
            <thead><tr><th>Produto</th><th>Qtd</th><th>Faturamento</th><th>Lucro</th></tr></thead>
            <tbody>{productsSold.slice(0, 10).map((p: any) => <tr key={p.product}><td>{p.product}</td><td>{p.quantity}</td><td>{money(p.total)}</td><td>{money(p.profit)}</td></tr>)}</tbody>
          </table>
        </section>

        <section className="panel">
          <h3>Produtos menos vendidos</h3>
          <table className="w-full text-sm">
            <thead><tr><th>Produto</th><th>Qtd</th><th>Faturamento</th></tr></thead>
            <tbody>{[...productsSold].sort((a: any,b: any) => a.quantity - b.quantity).slice(0, 10).map((p: any) => <tr key={p.product}><td>{p.product}</td><td>{p.quantity}</td><td>{money(p.total)}</td></tr>)}</tbody>
          </table>
        </section>

        <section className="panel">
          <h3>Estoque baixo</h3>
          <table className="w-full text-sm">
            <thead><tr><th>Produto</th><th>Atual</th><th>Mínimo</th><th>Preço</th></tr></thead>
            <tbody>{lowStock.map(p => <tr key={p.id}><td>{p.name}</td><td>{p.stock}</td><td>{p.min_stock}</td><td>{money(p.sale_price)}</td></tr>)}</tbody>
          </table>
        </section>

        <section className="panel">
          <h3>Fiado</h3>
          <table className="w-full text-sm">
            <thead><tr><th>Cliente</th><th>Descrição</th><th>Vencimento</th><th>Valor</th></tr></thead>
            <tbody>{fiado.map(f => <tr key={f.id}><td>{f.customers?.name || '-'}</td><td>{f.description}</td><td>{f.due_date ? brDate(f.due_date) : '-'}</td><td>{money(f.amount)}</td></tr>)}</tbody>
          </table>
        </section>
      </div>
    </div>
  )
}

function PDVPage() {
  const [cashSession, setCashSession] = useState<any>(null)
  const [homeShopAccount, setHomeShopAccount] = useState(false)
  const [products, setProducts] = useState<Product[]>([])
  const [customers, setCustomers] = useState<Customer[]>([])
  const [cart, setCart] = useState<CartItem[]>([])
  const [query, setQuery] = useState('')
  const [customerId, setCustomerId] = useState('')
  const [paymentMethod, setPaymentMethod] = useState('Dinheiro')
  const [saleDiscount, setSaleDiscount] = useState('')
  const [addition, setAddition] = useState('')
  const [amountPaid, setAmountPaid] = useState('')
  const [message, setMessage] = useState('')
  const [quickOpen, setQuickOpen] = useState(false)
  const [quickForm, setQuickForm] = useState<Product>(emptyProduct)
  const [quickMessage, setQuickMessage] = useState('')
  const [quickSaving, setQuickSaving] = useState(false)

  async function load() {
    const user_id = await getUserId()
    const isHomeShop = await isHomeShopAccount(user_id)
    setHomeShopAccount(isHomeShop)
    const openedCash = await getOpenCashSession(user_id)
    setCashSession(openedCash)
    const { data: p } = await supabase.from('products').select('*').eq('user_id', user_id).eq('is_active', true).order('name')
    const { data: c } = await supabase.from('customers').select('*').eq('user_id', user_id).order('name')
    setProducts(p || [])
    setCustomers(c || [])
  }

  useEffect(() => { load() }, [])

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase()
    if (!q) return products.slice(0, 8)
    return products.filter(p => p.name.toLowerCase().includes(q) || (p.barcode || '').toLowerCase().includes(q) || (p.product_code || '').toLowerCase().includes(q))
  }, [query, products])

  const subtotal = cart.reduce((a, i) => a + i.quantity * i.unit_price, 0)
  const itemDiscount = cart.reduce((a, i) => a + Number(i.discount || 0), 0)
  const total = Math.max(0, subtotal - itemDiscount - Number(saleDiscount || 0) + Number(addition || 0))
  const profit = cart.reduce((a, i) => a + ((i.unit_price - Number(i.product.cost_price || 0)) * i.quantity) - i.discount, 0) - Number(saleDiscount || 0) + Number(addition || 0)

  // Valor pago em dinheiro e troco. Em branco = valor exato.
  const isCash = paymentMethod === 'Dinheiro'
  const valorPago = isCash ? (amountPaid.trim() === '' ? total : Number(amountPaid || 0)) : total
  const troco = valorPago - total

  function addProduct(product: Product) {
    if (Number(product.stock) <= 0) return setMessage('Produto sem estoque.')
    setCart(current => {
      const found = current.find(i => i.product.id === product.id)
      if (found) return current.map(i => i.product.id === product.id ? { ...i, quantity: i.quantity + 1 } : i)
      return [...current, { product, quantity: 1, unit_price: Number(product.sale_price || 0), discount: 0 }]
    })
    setQuery('')
  }

  function updateItem(index: number, data: Partial<CartItem>) {
    setCart(c => c.map((item, i) => i === index ? { ...item, ...data } : item))
  }

  function openQuickAdd(term = '') {
    const value = term.trim()
    const digits = value.replace(/\s+/g, '')
    const isNumeric = /^\d+$/.test(digits)
    setQuickForm({
      ...emptyProduct,
      name: isNumeric ? '' : value,
      // Código de barras (EAN) costuma ter 8 dígitos ou mais; códigos internos são curtos.
      barcode: isNumeric && digits.length >= 8 ? digits : '',
      product_code: isNumeric && digits.length < 8 ? digits : '',
      is_active: true
    })
    setQuickMessage('')
    setQuickSaving(false)
    setQuickOpen(true)
  }

  async function saveQuickProduct(addToCart: boolean) {
    if (quickSaving) return
    const name = quickForm.name.trim()
    if (!name) return setQuickMessage('Informe o nome do produto.')
    const salePrice = Number(quickForm.sale_price || 0)
    if (salePrice <= 0) return setQuickMessage('Informe o preço de venda.')

    setQuickSaving(true)
    const user_id = await getUserId()
    const initialStock = Number(quickForm.stock || 0)

    const { data, error } = await supabase.from('products').insert({
      user_id,
      name,
      product_code: quickForm.product_code?.trim() || null,
      barcode: quickForm.barcode?.trim() || null,
      brand: quickForm.brand?.trim() || null,
      cost_price: Number(quickForm.cost_price || 0),
      sale_price: salePrice,
      stock: initialStock,
      min_stock: Number(quickForm.min_stock || 0),
      is_active: true
    }).select().single()

    if (error || !data) {
      setQuickSaving(false)
      return setQuickMessage(error?.message || 'Erro ao cadastrar produto.')
    }

    if (initialStock !== 0) {
      await supabase.from('stock_movements').insert({
        user_id,
        product_id: data.id,
        movement_type: 'entrada_cadastro',
        quantity: initialStock,
        reason: 'Cadastro rápido pelo PDV'
      })
    }

    const created = data as Product
    setQuickSaving(false)
    setQuickOpen(false)
    setQuickForm(emptyProduct)
    setQuickMessage('')
    setQuery('')
    await load()

    if (addToCart) {
      if (Number(created.stock) > 0) {
        addProduct(created)
        setMessage(`Produto "${created.name}" cadastrado e adicionado ao carrinho.`)
      } else {
        setMessage(`Produto "${created.name}" cadastrado, mas está sem estoque e não entrou no carrinho.`)
      }
    } else {
      setMessage(`Produto "${created.name}" cadastrado. Estoque: ${initialStock}.`)
    }
  }

  async function finishSale() {
    if (!cart.length) return setMessage('Carrinho vazio.')
    if (isCash && valorPago < total) return setMessage(`Valor pago é menor que o total. Falta ${money(total - valorPago)}.`)
    const user_id = await getUserId()

    // Na HOMEshop o caixa é permanente. Se a tela ainda estiver sem a sessão
    // por atraso de carregamento, tenta obtê-la novamente antes da venda.
    let activeCashSession = cashSession
    if (!activeCashSession && homeShopAccount) {
      activeCashSession = await getOpenCashSession(user_id)
      setCashSession(activeCashSession)
    }
    if (!activeCashSession) return setMessage('Abra o caixa antes de vender.')
    const seller = await getUserEmail()

    const { data: sale, error } = await supabase.from('sales').insert({
      user_id,
      customer_id: customerId || null,
      status: 'finalizada',
      payment_method: paymentMethod,
      subtotal,
      discount: itemDiscount + Number(saleDiscount || 0),
      addition: Number(addition || 0),
      total,
      profit,
      seller_name: seller,
      cash_session_id: activeCashSession?.id || null,
      amount_paid: isCash ? valorPago : (paymentMethod === 'Fiado' ? 0 : total),
      change_amount: isCash ? Math.max(0, troco) : 0
    }).select().single()

    if (error || !sale) {
      // Banco ainda sem as colunas de valor pago/troco? Tenta salvar sem elas.
      if (error && /amount_paid|change_amount/i.test(error.message || '')) {
        const retry = await supabase.from('sales').insert({
          user_id,
          customer_id: customerId || null,
          status: 'finalizada',
          payment_method: paymentMethod,
          subtotal,
          discount: itemDiscount + Number(saleDiscount || 0),
          addition: Number(addition || 0),
          total,
          profit,
          seller_name: seller,
          cash_session_id: activeCashSession?.id || null
        }).select().single()
        if (retry.error || !retry.data) return setMessage(retry.error?.message || 'Erro ao vender.')
        return finalizarVenda(retry.data, activeCashSession?.id || null)
      }
      return setMessage(error?.message || 'Erro ao vender.')
    }

    await finalizarVenda(sale, activeCashSession?.id || null)
  }

  async function finalizarVenda(sale: any, cashId: string | null) {
    const user_id = await getUserId()

    for (const item of cart) {
      await supabase.from('sale_items').insert({
        user_id,
        sale_id: sale.id,
        product_id: item.product.id,
        quantity: item.quantity,
        unit_price: item.unit_price,
        cost_price: item.product.cost_price,
        discount: item.discount,
        total: item.quantity * item.unit_price - item.discount,
        profit: (item.unit_price - item.product.cost_price) * item.quantity - item.discount
      })

      await supabase.from('products').update({ stock: Number(item.product.stock) - item.quantity }).eq('id', item.product.id).eq('user_id', user_id)

      await supabase.from('stock_movements').insert({
        user_id,
        product_id: item.product.id,
        movement_type: 'saida_venda',
        quantity: item.quantity * -1,
        reason: `Venda ${sale.id}`
      })
    }

    await supabase.from('financial_entries').insert({
      user_id,
      sale_id: sale.id,
      customer_id: customerId || null,
      description: `Venda ${sale.id}`,
      type: paymentMethod === 'Fiado' ? 'receber' : 'entrada',
      payment_method: paymentMethod,
      amount: total,
      due_date: paymentMethod === 'Fiado' ? today() : null,
      paid_at: paymentMethod === 'Fiado' ? null : new Date().toISOString(),
      cash_session_id: cashId
    })

    gerarCupom59mm({
      saleId: sale.id,
      settings: await getStoreSettings(),
      items: cart,
      subtotal,
      discount: itemDiscount + Number(saleDiscount || 0),
      addition: Number(addition || 0),
      total,
      payment: paymentMethod,
      valorPago: isCash ? valorPago : null,
      troco: isCash ? Math.max(0, troco) : null
    })

    setCart([])
    setSaleDiscount('')
    setAddition('')
    setAmountPaid('')
    setCustomerId('')
    setMessage(isCash && troco > 0 ? `Venda finalizada. Troco: ${money(troco)}.` : 'Venda finalizada.')
    await load()
  }

  return (
    <div className="space-y-4">
      {!cashSession && !homeShopAccount && <div className="panel border-yellow-500/40"><h3>Caixa fechado</h3><p className="text-yellow-300">Abra o caixa antes de usar o PDV.</p></div>}
    <div className="grid xl:grid-cols-3 gap-4">
      <section className="panel">
        <h3>Buscar produto</h3>
        <div className="relative">
          <Search className="absolute left-3 top-3.5 text-slate-500" size={18}/>
          <input
            className="input pl-10"
            placeholder="Nome, código ou código de barras"
            value={query}
            onChange={e => setQuery(e.target.value)}
            onKeyDown={e => {
              if (e.key !== 'Enter') return
              e.preventDefault()
              const q = query.trim().toLowerCase()
              if (!q) return
              const exact = products.find(p =>
                p.name.toLowerCase() === q ||
                String(p.product_code || '').toLowerCase() === q ||
                String(p.barcode || '').toLowerCase() === q
              )
              const matches = products.filter(p =>
                p.name.toLowerCase().includes(q) ||
                String(p.product_code || '').toLowerCase().includes(q) ||
                String(p.barcode || '').toLowerCase().includes(q)
              )
              const product = exact || (matches.length === 1 ? matches[0] : null)
              if (product) addProduct(product)
              else if (matches.length > 1) setMessage('Mais de um produto encontrado. Selecione o produto na lista.')
              else {
                setMessage('Produto não encontrado. Cadastre abaixo sem sair do PDV.')
                openQuickAdd(query)
              }
            }}
          />
        </div>
        <button className="btn2 mt-3 w-full" onClick={() => openQuickAdd(query)}>
          <Package size={16} className="mr-2"/> Cadastrar produto
        </button>
        <div className="mt-4 space-y-2">
          {filtered.map(p => <button key={p.id} onClick={() => addProduct(p)} className="mini w-full text-left hover:border-emerald-500"><div className="flex justify-between gap-3"><div><b>{p.name}</b><p className="text-xs text-slate-500">Cód: {p.product_code || '-'} • Qtd: {p.stock}</p></div><b>{money(p.sale_price)}</b></div></button>)}
          {!filtered.length && query.trim() && (
            <div className="mini space-y-3 text-center">
              <p className="text-sm text-slate-300">Nenhum produto encontrado para <b>"{query.trim()}"</b>.</p>
              <button className="btn w-full" onClick={() => openQuickAdd(query)}>Cadastrar "{query.trim()}"</button>
            </div>
          )}
        </div>
      </section>

      <section className="panel xl:col-span-2">
        <h3>Carrinho</h3>
        <table className="w-full text-sm">
          <thead><tr><th>Produto</th><th>Qtd</th><th>Preço</th><th>Desc.</th><th>Total</th><th></th></tr></thead>
          <tbody>{cart.map((item, index) => <tr key={item.product.id}><td>{item.product.name}</td><td><input className="input w-24" type="number" value={item.quantity} onChange={e => updateItem(index, { quantity: Number(e.target.value) })}/></td><td><input className="input w-28" type="number" value={item.unit_price} onChange={e => updateItem(index, { unit_price: Number(e.target.value) })}/></td><td><input className="input w-28" type="number" value={item.discount || ''} onChange={e => updateItem(index, { discount: Number(e.target.value || 0) })}/></td><td>{money(item.quantity * item.unit_price - item.discount)}</td><td><button className="btn-danger" onClick={() => setCart(c => c.filter((_, i) => i !== index))}><Trash2 size={14}/></button></td></tr>)}</tbody>
        </table>

        <div className="mt-5 grid md:grid-cols-4 gap-3">
          <select className="input" value={customerId} onChange={e => setCustomerId(e.target.value)}><option value="">Cliente não informado</option>{customers.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}</select>
          <select className="input" value={paymentMethod} onChange={e => setPaymentMethod(e.target.value)}><option>Dinheiro</option><option>Pix</option><option>Cartão débito</option><option>Cartão crédito</option><option>Fiado</option></select>
          <input className="input" type="number" placeholder="Desconto venda" value={saleDiscount} onChange={e => setSaleDiscount(e.target.value)}/>
          <input className="input" type="number" placeholder="Acréscimo" value={addition} onChange={e => setAddition(e.target.value)}/>
        </div>

        <div className="mt-5 grid md:grid-cols-4 gap-3">
          <div className="mini">Subtotal<br/><b>{money(subtotal)}</b></div>
          <div className="mini">Descontos<br/><b>{money(itemDiscount + Number(saleDiscount || 0))}</b></div>
          <div className="mini">Acréscimo<br/><b>{money(Number(addition || 0))}</b></div>
          <div className="mini">Total<br/><b className="text-2xl text-emerald-300">{money(total)}</b></div>
        </div>

        {isCash && cart.length > 0 && (
          <div className="mt-5 rounded-xl border border-emerald-500/30 bg-emerald-500/5 p-4 space-y-3">
            <div className="grid md:grid-cols-4 gap-3 items-end">
              <label className="md:col-span-2">
                <span className="label">Valor pago pelo cliente</span>
                <input
                  className="input"
                  type="number"
                  step="0.01"
                  min="0"
                  placeholder={`Em branco = valor exato (${money(total)})`}
                  value={amountPaid}
                  onChange={e => setAmountPaid(e.target.value)}
                />
              </label>
              <div className="mini">Valor pago<br/><b>{money(valorPago)}</b></div>
              <div className={`mini ${troco < 0 ? 'border-red-500/50' : 'border-emerald-500/40'}`}>
                {troco < 0 ? (
                  <>Falta<br/><b className="text-2xl text-red-300">{money(-troco)}</b></>
                ) : (
                  <>Troco<br/><b className="text-2xl text-emerald-300">{money(troco)}</b></>
                )}
              </div>
            </div>
            <div className="flex flex-wrap gap-2">
              <button type="button" className="btn2 min-h-0 px-3 py-1.5 text-xs" onClick={() => setAmountPaid(String(total))}>Valor exato ({money(total)})</button>
              {[10, 20, 50, 100, 200].map(v => (
                <button key={v} type="button" className="btn2 min-h-0 px-3 py-1.5 text-xs" onClick={() => setAmountPaid(String(v))}>{money(v)}</button>
              ))}
              {amountPaid !== '' && (
                <button type="button" className="btn2 min-h-0 px-3 py-1.5 text-xs" onClick={() => setAmountPaid('')}>Limpar</button>
              )}
            </div>
          </div>
        )}

        <button className="btn mt-5 w-full" disabled={!cart.length} onClick={finishSale}>Finalizar venda</button>
        {message && <p className="mt-4 mini">{message}</p>}
      </section>
    </div>

    {quickOpen && (
      <div className="fixed inset-0 z-50 flex items-start justify-center overflow-y-auto bg-black/70 p-3 sm:items-center">
        <form
          className="panel my-auto w-full max-w-2xl"
          onSubmit={e => { e.preventDefault(); saveQuickProduct(false) }}
        >
          <div className="mb-4 flex items-start justify-between gap-3">
            <div>
              <h3 className="mb-1">Cadastrar produto</h3>
              <p className="text-xs text-slate-400">Cadastro rápido sem sair do PDV.</p>
            </div>
            <button type="button" className="btn2 px-3" onClick={() => setQuickOpen(false)}><X size={16}/></button>
          </div>

          <div className="grid gap-3 sm:grid-cols-2">
            <label className="sm:col-span-2">
              <span className="label">Nome *</span>
              <input
                className="input"
                autoFocus
                value={quickForm.name}
                onChange={e => setQuickForm({ ...quickForm, name: e.target.value })}
              />
            </label>
            <label>
              <span className="label">Código interno</span>
              <input
                className="input"
                placeholder="Ex.: 000123"
                value={quickForm.product_code || ''}
                onChange={e => setQuickForm({ ...quickForm, product_code: e.target.value })}
              />
            </label>
            <label>
              <span className="label">Código de barras (EAN)</span>
              <input
                className="input"
                inputMode="numeric"
                value={quickForm.barcode || ''}
                onChange={e => setQuickForm({ ...quickForm, barcode: e.target.value })}
              />
            </label>
            <label>
              <span className="label">Preço de venda *</span>
              <input
                className="input"
                type="number"
                step="0.01"
                min="0"
                value={quickForm.sale_price}
                onChange={e => setQuickForm({ ...quickForm, sale_price: Number(e.target.value) })}
              />
            </label>
            <label>
              <span className="label">Custo</span>
              <input
                className="input"
                type="number"
                step="0.01"
                min="0"
                value={quickForm.cost_price}
                onChange={e => setQuickForm({ ...quickForm, cost_price: Number(e.target.value) })}
              />
            </label>
            <label>
              <span className="label">Estoque inicial</span>
              <input
                className="input"
                type="number"
                step="1"
                value={quickForm.stock}
                onChange={e => setQuickForm({ ...quickForm, stock: Number(e.target.value) })}
              />
            </label>
            <label>
              <span className="label">Estoque mínimo</span>
              <input
                className="input"
                type="number"
                step="1"
                min="0"
                value={quickForm.min_stock}
                onChange={e => setQuickForm({ ...quickForm, min_stock: Number(e.target.value) })}
              />
            </label>
            <label className="sm:col-span-2">
              <span className="label">Marca</span>
              <input
                className="input"
                value={quickForm.brand || ''}
                onChange={e => setQuickForm({ ...quickForm, brand: e.target.value })}
              />
            </label>
          </div>

          {quickMessage && <p className="mt-3 mini border-red-500/40 text-red-300">{quickMessage}</p>}

          <div className="mt-4 grid gap-3 sm:grid-cols-3">
            <button type="button" className="btn2" onClick={() => setQuickOpen(false)}>Cancelar</button>
            <button type="submit" className="btn2" disabled={quickSaving}>Salvar</button>
            <button type="button" className="btn" disabled={quickSaving} onClick={() => saveQuickProduct(true)}>
              Salvar e adicionar
            </button>
          </div>
        </form>
      </div>
    )}
    </div>
  )
}


function ProductsPage() {
  const [items, setItems] = useState<Product[]>([])
  const [form, setForm] = useState<Product>(emptyProduct)
  const [editingId, setEditingId] = useState<string | null>(null)
  const [message, setMessage] = useState('')
  const [productSearch, setProductSearch] = useState('')
  const [showInactive, setShowInactive] = useState(false)
  const [importing, setImporting] = useState(false)
  const fileInputRef = useRef<HTMLInputElement>(null)

  async function load() {
    const user_id = await getUserId()
    const { data, error } = await supabase
      .from('products')
      .select('*')
      .eq('user_id', user_id)
      .order('created_at', { ascending: false })

    if (error) setMessage(error.message)
    setItems(data || [])
  }

  useEffect(() => { load() }, [])

  async function save(e: React.FormEvent) {
    e.preventDefault()
    const user_id = await getUserId()

    const payload = {
      ...form,
      user_id,
      cost_price: Number(form.cost_price || 0),
      sale_price: Number(form.sale_price || 0),
      stock: Number(form.stock || 0),
      min_stock: Number(form.min_stock || 0)
    }

    if (editingId) {
      const { error } = await supabase
        .from('products')
        .update(payload)
        .eq('id', editingId)
        .eq('user_id', user_id)

      if (error) return setMessage(error.message)
      setMessage('Produto alterado com sucesso.')
    } else {
      const { error } = await supabase.from('products').insert(payload)
      if (error) return setMessage(error.message)
      setMessage('Produto adicionado com sucesso.')
    }

    setForm(emptyProduct)
    setEditingId(null)
    await load()
  }

  function edit(item: Product) {
    setEditingId(item.id || null)
    setForm({
      ...emptyProduct,
      ...item,
      cost_price: Number(item.cost_price || 0),
      sale_price: Number(item.sale_price || 0),
      stock: Number(item.stock || 0),
      min_stock: Number(item.min_stock || 0)
    })
    window.scrollTo({ top: 0, behavior: 'smooth' })
  }

  async function setProductActive(item: Product) {
    if (!item.id) return
    const nextActive = item.is_active === false
    const verb = nextActive ? 'reativar' : 'inativar'
    if (!confirm(`Deseja ${verb} o produto "${item.name}"? ${nextActive ? 'Ele voltará a aparecer nas operações.' : 'Ele sairá das novas vendas e lançamentos, mas o histórico será preservado.'}`)) return

    const user_id = await getUserId()
    const { error } = await supabase
      .from('products')
      .update({ is_active: nextActive })
      .eq('id', item.id)
      .eq('user_id', user_id)

    if (error) return setMessage(error.message)
    setMessage(nextActive ? 'Produto reativado.' : 'Produto inativado. Histórico preservado.')
    await load()
  }

  function cancelEdit() {
    setEditingId(null)
    setForm(emptyProduct)
    setMessage('')
  }

  function exportarCsv() {
    if (!items.length) return setMessage('Não há produtos para exportar.')
    const csv = montarCsvProdutos(items)
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8' })
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a')
    a.href = url
    a.download = `estoque-${today()}.csv`
    a.click()
    URL.revokeObjectURL(url)
    setMessage(`Planilha exportada com ${items.length} produto(s). Edite no Excel e use "Importar planilha".`)
  }

  async function importarPlanilha(file: File) {
    if (importing) return
    setImporting(true)
    setMessage('')
    try {
      const linhas = await lerLinhasPlanilha(file)
      if (linhas.length < 2) return setMessage('Planilha vazia ou sem linhas de dados.')

      const col = mapearColunas(linhas[0])
      if (col.nome < 0 && col.id < 0 && col.barras < 0 && col.codigo < 0) {
        return setMessage('Não encontrei colunas de ID, Nome, Código ou Barras. Exporte a planilha como modelo.')
      }

      const user_id = await getUserId()
      const byId = new Map(items.map(p => [String(p.id), p]))
      const byBarras = new Map(items.filter(p => p.barcode).map(p => [String(p.barcode).toLowerCase().trim(), p]))
      const byCodigo = new Map(items.filter(p => p.product_code).map(p => [String(p.product_code).toLowerCase().trim(), p]))
      const byNome = new Map(items.map(p => [p.name.toLowerCase().trim(), p]))

      const updates: { id: string; dados: any; nome: string }[] = []
      const inserts: any[] = []
      let ignoradas = 0

      const cel = (linha: any[], campo: string) => (col[campo] >= 0 ? linha[col[campo]] : undefined)
      const texto = (v: any) => String(v ?? '').trim()

      for (let i = 1; i < linhas.length; i++) {
        const linha = linhas[i]
        if (!linha || linha.every(c => String(c ?? '').trim() === '')) continue

        const id = texto(cel(linha, 'id'))
        const nome = texto(cel(linha, 'nome'))
        const codigo = texto(cel(linha, 'codigo'))
        const barras = texto(cel(linha, 'barras'))
        if (!id && !nome && !codigo && !barras) { ignoradas++; continue }

        const alvo =
          (id && byId.get(id)) ||
          (barras && byBarras.get(barras.toLowerCase())) ||
          (codigo && byCodigo.get(codigo.toLowerCase())) ||
          (nome && byNome.get(nome.toLowerCase())) ||
          null

        const estoque = col.estoque >= 0 ? parseNumeroPlanilha(cel(linha, 'estoque')) : null
        const valorPago = col.valor_pago >= 0 ? parseNumeroPlanilha(cel(linha, 'valor_pago')) : null
        const valorVenda = col.valor_venda >= 0 ? parseNumeroPlanilha(cel(linha, 'valor_venda')) : null
        const minimo = col.estoque_minimo >= 0 ? parseNumeroPlanilha(cel(linha, 'estoque_minimo')) : null
        const ativo = col.ativo >= 0 ? parseAtivoPlanilha(cel(linha, 'ativo')) : null

        if (alvo) {
          const dados: any = {}
          if (nome && alvo.name !== nome) dados.name = nome
          if (codigo !== undefined && col.codigo >= 0) dados.product_code = codigo || null
          if (barras !== undefined && col.barras >= 0) dados.barcode = barras || null
          if (col.marca >= 0) dados.brand = texto(cel(linha, 'marca')) || null
          if (estoque != null) dados.stock = estoque
          if (valorPago != null) dados.cost_price = valorPago
          if (valorVenda != null) dados.sale_price = valorVenda
          if (minimo != null) dados.min_stock = minimo
          if (ativo != null) dados.is_active = ativo
          if (Object.keys(dados).length && alvo.id) updates.push({ id: alvo.id, dados, nome: alvo.name })
        } else if (nome) {
          inserts.push({
            user_id,
            name: nome,
            product_code: codigo || null,
            barcode: barras || null,
            brand: texto(cel(linha, 'marca')) || null,
            cost_price: valorPago ?? 0,
            sale_price: valorVenda ?? 0,
            stock: estoque ?? 0,
            min_stock: minimo ?? 0,
            is_active: ativo ?? true
          })
        } else {
          ignoradas++
        }
      }

      if (!updates.length && !inserts.length) {
        return setMessage(`Nada para importar.${ignoradas ? ` ${ignoradas} linha(s) sem correspondência.` : ''}`)
      }

      const resumo = [
        updates.length ? `${updates.length} produto(s) atualizado(s)` : '',
        inserts.length ? `${inserts.length} produto(s) novo(s)` : '',
        ignoradas ? `${ignoradas} linha(s) ignorada(s)` : ''
      ].filter(Boolean).join(', ')

      if (!confirm(`Importar planilha "${file.name}"?\n\n${resumo}\n\nContinuar?`)) {
        return setMessage('Importação cancelada.')
      }

      let falhas = 0
      for (const u of updates) {
        const { error } = await supabase.from('products').update(u.dados).eq('id', u.id).eq('user_id', user_id)
        if (error) falhas++
      }
      if (inserts.length) {
        const { error } = await supabase.from('products').insert(inserts)
        if (error) falhas++
      }

      await load()
      setMessage(`Importação concluída: ${resumo}.${falhas ? ` ${falhas} falha(s): verifique os dados.` : ''}`)
    } catch (err: any) {
      setMessage(`Erro ao importar: ${err?.message || err}`)
    } finally {
      setImporting(false)
      if (fileInputRef.current) fileInputRef.current.value = ''
    }
  }

  const filteredItems = items.filter(p => {
    if (!showInactive && p.is_active === false) return false
    const q = productSearch.trim().toLowerCase()
    return !q ||
      p.name.toLowerCase().includes(q) ||
      String(p.product_code || '').toLowerCase().includes(q) ||
      String(p.barcode || '').toLowerCase().includes(q)
  })

  const inactiveCount = items.filter(p => p.is_active === false).length

  return (
    <div className="space-y-4">
      <form onSubmit={save} className="panel">
        <div className="flex items-center justify-between gap-3 mb-4">
          <h3>{editingId ? 'Alterar produto' : 'Adicionar produto'}</h3>
          {editingId && <button type="button" className="btn2" onClick={cancelEdit}>Cancelar edição</button>}
        </div>

        <div className="grid md:grid-cols-4 gap-3">
          <div>
            <label className="label">Nome do produto</label>
            <input className="input" placeholder="Ex: Fone Bluetooth X10" value={form.name} onChange={e => setForm({ ...form, name: e.target.value })} required />
          </div>

          <div>
            <label className="label">Código do produto</label>
            <input className="input" placeholder="Ex: PROD-001" value={form.product_code || ''} onChange={e => setForm({ ...form, product_code: e.target.value })} />
          </div>

          <div>
            <label className="label">Código de barras</label>
            <input className="input" placeholder="Ex: 789100000001" value={form.barcode || ''} onChange={e => setForm({ ...form, barcode: e.target.value })} />
          </div>

          <div>
            <label className="label">Marca</label>
            <input className="input" placeholder="Ex: JBL, Samsung, Genérico" value={form.brand || ''} onChange={e => setForm({ ...form, brand: e.target.value })} />
          </div>

          <div>
            <label className="label">Quantidade</label>
            <input className="input" type="number" placeholder="Ex: 10" value={form.stock || ''} onChange={e => setForm({ ...form, stock: Number(e.target.value || 0) })} />
          </div>

          <div>
            <label className="label">Valor pago</label>
            <input className="input" type="number" step="0.01" placeholder="Ex: 25.00" value={form.cost_price || ''} onChange={e => setForm({ ...form, cost_price: Number(e.target.value || 0) })} />
          </div>

          <div>
            <label className="label">Valor final</label>
            <input className="input" type="number" step="0.01" placeholder="Ex: 49.90" value={form.sale_price || ''} onChange={e => setForm({ ...form, sale_price: Number(e.target.value || 0) })} />
          </div>

          <div>
            <label className="label">Estoque mínimo</label>
            <input className="input" type="number" placeholder="Ex: 3" value={form.min_stock || ''} onChange={e => setForm({ ...form, min_stock: Number(e.target.value || 0) })} />
          </div>
        </div>

        <button className="btn mt-4">{editingId ? 'Salvar alterações' : 'Adicionar produto'}</button>
        {message && <p className="mini mt-4">{message}</p>}
      </form>

      <section className="panel">
        <div className="flex flex-wrap items-center justify-between gap-3 mb-3">
          <h3>Consultar produtos</h3>
          <div className="flex flex-wrap items-center gap-2">
            <button type="button" className="btn2" onClick={exportarCsv} disabled={importing}>
              <Download size={16} className="mr-2" /> Exportar CSV
            </button>
            <button type="button" className="btn2" onClick={() => fileInputRef.current?.click()} disabled={importing}>
              <Upload size={16} className="mr-2" /> {importing ? 'Importando...' : 'Importar planilha'}
            </button>
            <input
              ref={fileInputRef}
              type="file"
              accept=".csv,.xlsx,.xls,text/csv"
              className="hidden"
              onChange={e => {
                const f = e.target.files?.[0]
                if (f) importarPlanilha(f)
              }}
            />
            <label className="flex items-center gap-2 text-sm cursor-pointer">
              <input type="checkbox" checked={showInactive} onChange={e => setShowInactive(e.target.checked)} />
              Mostrar inativos ({inactiveCount})
            </label>
          </div>
        </div>
        <input
          className="input mb-4"
          placeholder="Pesquisar produto por nome, código ou código de barras"
          value={productSearch}
          onChange={e => setProductSearch(e.target.value)}
        />
        <div className="overflow-auto">
          <table className="w-full text-sm">
            <thead>
              <tr>
                <th>Produto</th>
                <th>Código</th>
                <th>Barras</th>
                <th>Qtd</th>
                <th>Pago</th>
                <th>Final</th>
                <th>Marca</th>
                <th>Status</th>
                <th>Ações</th>
              </tr>
            </thead>
            <tbody>
              {filteredItems.map(p => (
                <tr key={p.id}>
                  <td>{p.name}</td>
                  <td>{p.product_code || '-'}</td>
                  <td>{p.barcode || '-'}</td>
                  <td>{p.stock}</td>
                  <td>{money(p.cost_price)}</td>
                  <td>{money(p.sale_price)}</td>
                  <td>{p.brand || '-'}</td>
                  <td>{p.is_active === false ? 'Inativo' : 'Ativo'}</td>
                  <td className="space-x-2 whitespace-nowrap">
                    <button className="btn2" onClick={() => edit(p)}>Alterar</button>
                    <button className={p.is_active === false ? "btn2" : "btn-danger"} onClick={() => setProductActive(p)}>{p.is_active === false ? 'Reativar' : 'Inativar'}</button>
                  </td>
                </tr>
              ))}
              {!filteredItems.length && <tr><td colSpan={9} className="text-slate-500">{items.length ? 'Nenhum produto ativo corresponde à pesquisa.' : 'Nenhum produto cadastrado.'}</td></tr>}
            </tbody>
          </table>
        </div>
      </section>
    </div>
  )
}


function CustomersPage() {
  const [items, setItems] = useState<Customer[]>([])
  const [form, setForm] = useState<Customer>(emptyCustomer)
  const [editingId, setEditingId] = useState<string | null>(null)
  const [message, setMessage] = useState('')

  async function load() {
    const user_id = await getUserId()
    const { data, error } = await supabase
      .from('customers')
      .select('*')
      .eq('user_id', user_id)
      .order('created_at', { ascending: false })

    if (error) setMessage(error.message)
    setItems(data || [])
  }

  useEffect(() => { load() }, [])

  async function save(e: React.FormEvent) {
    e.preventDefault()
    const user_id = await getUserId()
    const payload = { ...form, user_id }

    if (editingId) {
      const { error } = await supabase
        .from('customers')
        .update(payload)
        .eq('id', editingId)
        .eq('user_id', user_id)

      if (error) return setMessage(error.message)
      setMessage('Cliente alterado com sucesso.')
    } else {
      const { error } = await supabase.from('customers').insert(payload)
      if (error) return setMessage(error.message)
      setMessage('Cliente adicionado com sucesso.')
    }

    setForm(emptyCustomer)
    setEditingId(null)
    await load()
  }

  function edit(item: Customer) {
    setEditingId(item.id || null)
    setForm({ ...emptyCustomer, ...item })
    window.scrollTo({ top: 0, behavior: 'smooth' })
  }

  async function remove(id?: string) {
    if (!id) return
    if (!confirm('Deseja excluir este cliente?')) return

    const user_id = await getUserId()
    const { error } = await supabase
      .from('customers')
      .delete()
      .eq('id', id)
      .eq('user_id', user_id)

    if (error) return setMessage(error.message)
    setMessage('Cliente excluído.')
    await load()
  }

  function openWhatsApp(customer: Customer) {
    const raw = String(customer.phone || '').replace(/\D/g, '')
    if (!raw) return alert('Cliente sem contato/WhatsApp.')
    const phone = raw.startsWith('55') ? raw : `55${raw}`
    window.open(`https://wa.me/${phone}?text=${encodeURIComponent(`Olá ${customer.name}, tudo bem?`)}`, '_blank')
  }

  function cancelEdit() {
    setEditingId(null)
    setForm(emptyCustomer)
    setMessage('')
  }

  return (
    <div className="space-y-4">
      <form onSubmit={save} className="panel">
        <div className="flex items-center justify-between gap-3 mb-4">
          <h3>{editingId ? 'Alterar cliente' : 'Adicionar cliente'}</h3>
          {editingId && <button type="button" className="btn2" onClick={cancelEdit}>Cancelar edição</button>}
        </div>

        <div className="grid md:grid-cols-3 gap-3">
          <div>
            <label className="label">Nome</label>
            <input className="input" placeholder="Nome do cliente" value={form.name} onChange={e => setForm({ ...form, name: e.target.value })} required />
          </div>

          <div>
            <label className="label">CPF/CNPJ</label>
            <input className="input" placeholder="CPF ou CNPJ" value={form.document || ''} onChange={e => setForm({ ...form, document: e.target.value })} />
          </div>

          <div>
            <label className="label">Contato / WhatsApp</label>
            <input className="input" placeholder="(41) 99999-9999" value={form.phone || ''} onChange={e => setForm({ ...form, phone: e.target.value })} />
          </div>

          <div>
            <label className="label">Endereço</label>
            <input className="input" placeholder="Endereço" value={form.address || ''} onChange={e => setForm({ ...form, address: e.target.value })} />
          </div>

          <div className="md:col-span-2">
            <label className="label">Observações</label>
            <input className="input" placeholder="Observações" value={form.notes || ''} onChange={e => setForm({ ...form, notes: e.target.value })} />
          </div>
        </div>

        <button className="btn mt-4">{editingId ? 'Salvar alterações' : 'Adicionar cliente'}</button>
        {message && <p className="mini mt-4">{message}</p>}
      </form>

      <section className="panel">
        <h3>Consultar clientes</h3>
        <div className="overflow-auto">
          <table className="w-full text-sm">
            <thead>
              <tr>
                <th>Nome</th>
                <th>CPF/CNPJ</th>
                <th>Contato</th>
                <th>Endereço</th>
                <th>Obs</th>
                <th>Ações</th>
              </tr>
            </thead>
            <tbody>
              {items.map(c => (
                <tr key={c.id}>
                  <td>{c.name}</td>
                  <td>{c.document || '-'}</td>
                  <td>{c.phone || '-'}</td>
                  <td>{c.address || '-'}</td>
                  <td>{c.notes || '-'}</td>
                  <td className="space-x-2 whitespace-nowrap">
                    <button className="btn2" onClick={() => openWhatsApp(c)}>WhatsApp</button>
                    <button className="btn2" onClick={() => edit(c)}>Alterar</button>
                    <button className="btn-danger" onClick={() => remove(c.id)}>Excluir</button>
                  </td>
                </tr>
              ))}
              {!items.length && <tr><td colSpan={6} className="text-slate-500">Nenhum cliente cadastrado.</td></tr>}
            </tbody>
          </table>
        </div>
      </section>
    </div>
  )
}


function SettingsPage() {
  const [form, setForm] = useState<any>({ store_name: '', cnpj: '', phone: '', address: '', logo_url: '', theme: 'dark' })
  const [saved, setSaved] = useState(false)
  const [uploading, setUploading] = useState(false)

  useEffect(() => {
    async function load() {
      const settings = await getStoreSettings()
      setForm(settings)
    }
    load()
  }, [])

  async function handleLogoUpload(file?: File) {
    if (!file) return
    if (file.size > 50 * 1024 * 1024) {
      alert('A logo pode ter no máximo 50MB.')
      return
    }

    setUploading(true)
    try {
      const url = await uploadStoreLogo(file)
      setForm({ ...form, logo_url: url })
    } catch (err: any) {
      alert(err.message || 'Erro ao enviar logo.')
    }
    setUploading(false)
  }

  async function save(e: React.FormEvent) {
    e.preventDefault()
    const user_id = await getUserId()

    if (form.id) {
      await supabase.from('store_settings').update(form).eq('id', form.id).eq('user_id', user_id)
    } else {
      const { data } = await supabase.from('store_settings').insert({ ...form, user_id }).select().single()
      if (data) setForm(data)
    }

    window.dispatchEvent(
      new CustomEvent('store-settings-updated', {
        detail: { store_name: form.store_name || 'Minha Loja' }
      })
    )
    setSaved(true)
  }

  return (
    <form onSubmit={save} className="panel">
      <h3>Configurações da loja</h3>

      <div className="grid md:grid-cols-2 gap-4">
        <input className="input" placeholder="Nome da loja" value={form.store_name || ''} onChange={e => setForm({ ...form, store_name: e.target.value })} />
        <input className="input" placeholder="CNPJ" value={form.cnpj || ''} onChange={e => setForm({ ...form, cnpj: e.target.value })} />
        <input className="input" placeholder="Telefone" value={form.phone || ''} onChange={e => setForm({ ...form, phone: e.target.value })} />
        <input className="input" placeholder="Endereço" value={form.address || ''} onChange={e => setForm({ ...form, address: e.target.value })} />

        <div className="md:col-span-2">
          <label className="label">Logo da empresa</label>
          <p className="text-sm text-slate-400 mb-2">
            Envie a logo da loja. O arquivo pode ter até 50MB. Esta imagem será usada nos PDFs gerados pelo sistema, como romaneio e ordem de serviço.
          </p>
          <input className="input" type="file" accept="image/*" onChange={e => handleLogoUpload(e.target.files?.[0])} />
          {uploading && <p className="text-sm text-emerald-300 mt-2">Enviando logo...</p>}
          {form.logo_url && (
            <div className="mt-3 flex items-center gap-4">
              <img src={form.logo_url} alt="Logo" className="h-20 rounded-xl border border-slate-700 bg-white p-2" />
              <input className="input" value={form.logo_url || ''} onChange={e => setForm({ ...form, logo_url: e.target.value })} />
            </div>
          )}
        </div>

        <select className="input" value={form.theme || 'dark'} onChange={e => setForm({ ...form, theme: e.target.value })}>
          <option value="dark">Tema escuro</option>
          <option value="light">Tema claro</option>
        </select>
      </div>

      <button className="btn mt-4">Salvar</button>
      {saved && <p className="mt-3 text-sm text-emerald-300">Salvo.</p>}
    </form>
  )
}

function CustomerHistoryPage() {
  const [customers, setCustomers] = useState<Customer[]>([])
  const [selectedCustomerId, setSelectedCustomerId] = useState('')
  const [customer, setCustomer] = useState<Customer | null>(null)
  const [sales, setSales] = useState<any[]>([])
  const [saleItems, setSaleItems] = useState<any[]>([])
  const [orders, setOrders] = useState<any[]>([])
  const [financial, setFinancial] = useState<any[]>([])
  const [returns, setReturns] = useState<any[]>([])
  const [warranties, setWarranties] = useState<any[]>([])
  const [reservations, setReservations] = useState<any[]>([])
  const [loading, setLoading] = useState(false)

  async function loadCustomers() {
    const user_id = await getUserId()
    const { data } = await supabase
      .from('customers')
      .select('*')
      .eq('user_id', user_id)
      .order('name')

    setCustomers(data || [])
  }

  useEffect(() => { loadCustomers() }, [])

  async function loadHistory(customerId: string) {
    setSelectedCustomerId(customerId)
    setLoading(true)

    const user_id = await getUserId()
    const selected = customers.find(c => c.id === customerId) || null
    setCustomer(selected)

    const { data: salesData } = await supabase
      .from('sales')
      .select('*')
      .eq('user_id', user_id)
      .eq('customer_id', customerId)
      .order('created_at', { ascending: false })

    const saleIds = (salesData || []).map((s: any) => s.id)

    let itemsData: any[] = []
    if (saleIds.length) {
      const { data } = await supabase
        .from('sale_items')
        .select('*, products(name, product_code, barcode)')
        .eq('user_id', user_id)
        .in('sale_id', saleIds)

      itemsData = data || []
    }

    setSales(salesData || [])
    setSaleItems(itemsData)

    // Ordens de serviço da V19. Tenta consultar service_orders; se a tabela não existir ainda, ignora sem quebrar a tela.
    try {
      const { data } = await supabase
        .from('service_orders')
        .select('*')
        .eq('user_id', user_id)
        .or(`customer_id.eq.${customerId},customer_name.ilike.%${selected?.name || ''}%`)
        .order('created_at', { ascending: false })
      setOrders(data || [])
    } catch {
      setOrders([])
    }

    const { data: finData } = await supabase
      .from('financial_entries')
      .select('*')
      .eq('user_id', user_id)
      .eq('customer_id', customerId)
      .order('created_at', { ascending: false })

    setFinancial(finData || [])

    try {
      const { data } = await supabase
        .from('customer_returns')
        .select('*')
        .eq('user_id', user_id)
        .eq('customer_id', customerId)
        .order('created_at', { ascending: false })
      setReturns(data || [])
    } catch {
      setReturns([])
    }

    try {
      const { data } = await supabase
        .from('warranties')
        .select('*, products(name)')
        .eq('user_id', user_id)
        .eq('customer_id', customerId)
        .order('created_at', { ascending: false })
      setWarranties(data || [])
    } catch {
      setWarranties([])
    }

    try {
      const { data } = await supabase
        .from('product_reservations')
        .select('*, products(name)')
        .eq('user_id', user_id)
        .eq('customer_id', customerId)
        .order('created_at', { ascending: false })
      setReservations(data || [])
    } catch {
      setReservations([])
    }

    setLoading(false)
  }

  const validSales = sales.filter(s => s.status !== 'cancelada')
  const totalSpent = validSales.reduce((acc, s) => acc + Number(s.total || 0), 0)
  const totalProfit = validSales.reduce((acc, s) => acc + Number(s.profit || 0), 0)
  const pendingDebt = financial
    .filter(f => (f.type === 'receber' || f.type === 'fiado') && !f.paid_at)
    .reduce((acc, f) => acc + Number(f.amount || 0), 0)

  const paidTotal = financial
    .filter(f => f.paid_at)
    .reduce((acc, f) => acc + Number(f.amount || 0), 0)

  const lastPurchase = validSales.length
    ? validSales.map(s => s.created_at).sort().reverse()[0]
    : ''

  function openWhatsApp() {
    if (!customer?.phone) {
      alert('Cliente sem WhatsApp/contato cadastrado.')
      return
    }

    const phone = String(customer.phone).replace(/\D/g, '')
    const finalPhone = phone.startsWith('55') ? phone : `55${phone}`
    const msg = `Olá ${customer.name}, tudo bem? Aqui é da loja.`
    window.open(`https://wa.me/${finalPhone}?text=${encodeURIComponent(msg)}`, '_blank')
  }

  function renderSaleItems(saleId: string) {
    const items = saleItems.filter(i => i.sale_id === saleId)
    if (!items.length) return <span className="text-slate-500">Sem itens vinculados.</span>

    return (
      <div className="space-y-1">
        {items.map(item => (
          <div key={item.id} className="text-xs text-slate-400">
            {item.products?.name || 'Produto'} — {item.quantity}x {money(item.unit_price)} = {money(item.total)}
          </div>
        ))}
      </div>
    )
  }

  return (
    <div className="space-y-4">
      <section className="panel">
        <h3>Buscar cliente</h3>
        <div className="grid md:grid-cols-3 gap-3">
          <select
            className="input md:col-span-2"
            value={selectedCustomerId}
            onChange={e => loadHistory(e.target.value)}
          >
            <option value="">Selecione um cliente</option>
            {customers.map(c => (
              <option key={c.id} value={c.id}>
                {c.name} {c.phone ? `- ${c.phone}` : ''}
              </option>
            ))}
          </select>

          <button className="btn2" onClick={loadCustomers}>Atualizar clientes</button>
        </div>
      </section>

      {loading && <section className="panel">Carregando histórico...</section>}

      {customer && !loading && (
        <>
          <section className="panel">
            <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
              <div>
                <h3 className="mb-1">{customer.name}</h3>
                <p className="text-sm text-slate-400">CPF/CNPJ: {customer.document || '-'}</p>
                <p className="text-sm text-slate-400">Contato: {customer.phone || '-'}</p>
                <p className="text-sm text-slate-400">Endereço: {customer.address || '-'}</p>
                <p className="text-sm text-slate-400">Obs: {customer.notes || '-'}</p>
              </div>

              <button className="btn" onClick={openWhatsApp}>
                Enviar WhatsApp
              </button>
            </div>
          </section>

          <div className="grid md:grid-cols-5 gap-4">
            <div className="card"><p className="text-slate-400">Total gasto</p><strong className="text-2xl">{money(totalSpent)}</strong></div>
            <div className="card"><p className="text-slate-400">Compras</p><strong className="text-2xl">{validSales.length}</strong></div>
            <div className="card"><p className="text-slate-400">Fiado aberto</p><strong className="text-2xl">{money(pendingDebt)}</strong></div>
            <div className="card"><p className="text-slate-400">Pagamentos</p><strong className="text-2xl">{money(paidTotal)}</strong></div>
            <div className="card"><p className="text-slate-400">Última compra</p><strong className="text-xl">{lastPurchase ? brDate(lastPurchase) : '-'}</strong></div>
          </div>

          <section className="panel">
            <h3>Todas as compras</h3>
            <table className="w-full text-sm">
              <thead>
                <tr>
                  <th>Data</th>
                  <th>Pagamento</th>
                  <th>Status</th>
                  <th>Itens</th>
                  <th>Total</th>
                  <th>Lucro</th>
                </tr>
              </thead>
              <tbody>
                {validSales.map(s => (
                  <tr key={s.id}>
                    <td>{new Date(s.created_at).toLocaleString('pt-BR')}</td>
                    <td>{s.payment_method || '-'}</td>
                    <td>{s.status || '-'}</td>
                    <td>{renderSaleItems(s.id)}</td>
                    <td>{money(s.total)}</td>
                    <td>{money(s.profit)}</td>
                  </tr>
                ))}
                {!validSales.length && <tr><td colSpan={6} className="text-slate-500">Nenhuma compra encontrada.</td></tr>}
              </tbody>
            </table>
          </section>

          <section className="panel">
            <h3>Ordens de serviço</h3>
            <table className="w-full text-sm">
              <thead>
                <tr>
                  <th>Data</th>
                  <th>Descrição/Produto</th>
                  <th>Total</th>
                  <th>Pago</th>
                  <th>Entregue</th>
                </tr>
              </thead>
              <tbody>
                {orders.map(o => (
                  <tr key={o.id}>
                    <td>{o.created_at ? new Date(o.created_at).toLocaleString('pt-BR') : '-'}</td>
                    <td>{o.product_name || o.description || o.service_description || '-'}</td>
                    <td>{money(o.total || o.total_amount || 0)}</td>
                    <td>{o.is_paid || o.paid ? <span className="tag-green">Pago</span> : <span className="tag-yellow">Pendente</span>}</td>
                    <td>{o.is_delivered || o.delivered ? <span className="tag-green">Entregue</span> : <span className="tag-yellow">Pendente</span>}</td>
                  </tr>
                ))}
                {!orders.length && <tr><td colSpan={5} className="text-slate-500">Nenhuma ordem encontrada.</td></tr>}
              </tbody>
            </table>
          </section>

          <div className="grid xl:grid-cols-2 gap-4">
            <section className="panel">
              <h3>Fiado / contas a receber</h3>
              <table className="w-full text-sm">
                <thead>
                  <tr>
                    <th>Data</th>
                    <th>Descrição</th>
                    <th>Vencimento</th>
                    <th>Valor</th>
                    <th>Status</th>
                  </tr>
                </thead>
                <tbody>
                  {financial.filter(f => f.type === 'receber' || f.type === 'fiado').map(f => (
                    <tr key={f.id}>
                      <td>{new Date(f.created_at).toLocaleString('pt-BR')}</td>
                      <td>{f.description}</td>
                      <td>{f.due_date ? brDate(f.due_date) : '-'}</td>
                      <td>{money(f.amount)}</td>
                      <td>{f.paid_at ? <span className="tag-green">Pago</span> : <span className="tag-yellow">Aberto</span>}</td>
                    </tr>
                  ))}
                  {!financial.filter(f => f.type === 'receber' || f.type === 'fiado').length && <tr><td colSpan={5} className="text-slate-500">Nenhum fiado encontrado.</td></tr>}
                </tbody>
              </table>
            </section>

            <section className="panel">
              <h3>Pagamentos</h3>
              <table className="w-full text-sm">
                <thead>
                  <tr>
                    <th>Data</th>
                    <th>Descrição</th>
                    <th>Forma</th>
                    <th>Valor</th>
                  </tr>
                </thead>
                <tbody>
                  {financial.filter(f => f.paid_at).map(f => (
                    <tr key={f.id}>
                      <td>{new Date(f.paid_at).toLocaleString('pt-BR')}</td>
                      <td>{f.description}</td>
                      <td>{f.payment_method || '-'}</td>
                      <td>{money(f.amount)}</td>
                    </tr>
                  ))}
                  {!financial.filter(f => f.paid_at).length && <tr><td colSpan={4} className="text-slate-500">Nenhum pagamento encontrado.</td></tr>}
                </tbody>
              </table>
            </section>

            <section className="panel">
              <h3>Produtos reservados</h3>
              <table className="w-full text-sm">
                <thead>
                  <tr>
                    <th>Data</th>
                    <th>Produto</th>
                    <th>Qtd</th>
                    <th>Status</th>
                    <th>Observação</th>
                  </tr>
                </thead>
                <tbody>
                  {reservations.map(r => (
                    <tr key={r.id}>
                      <td>{r.created_at ? new Date(r.created_at).toLocaleString('pt-BR') : '-'}</td>
                      <td>{r.products?.name || r.product_name || '-'}</td>
                      <td>{r.quantity || '-'}</td>
                      <td>{r.status || '-'}</td>
                      <td>{r.notes || '-'}</td>
                    </tr>
                  ))}
                  {!reservations.length && <tr><td colSpan={5} className="text-slate-500">Nenhuma reserva encontrada.</td></tr>}
                </tbody>
              </table>
            </section>

            <section className="panel">
              <h3>Trocas e devoluções</h3>
              <table className="w-full text-sm">
                <thead>
                  <tr>
                    <th>Data</th>
                    <th>Produto</th>
                    <th>Motivo</th>
                    <th>Valor</th>
                    <th>Status</th>
                  </tr>
                </thead>
                <tbody>
                  {returns.map(r => (
                    <tr key={r.id}>
                      <td>{r.created_at ? new Date(r.created_at).toLocaleString('pt-BR') : '-'}</td>
                      <td>{r.product_name || '-'}</td>
                      <td>{r.reason || '-'}</td>
                      <td>{money(r.amount || 0)}</td>
                      <td>{r.status || '-'}</td>
                    </tr>
                  ))}
                  {!returns.length && <tr><td colSpan={5} className="text-slate-500">Nenhuma troca/devolução encontrada.</td></tr>}
                </tbody>
              </table>
            </section>

            <section className="panel xl:col-span-2">
              <h3>Garantias</h3>
              <table className="w-full text-sm">
                <thead>
                  <tr>
                    <th>Produto</th>
                    <th>Nº série/IMEI</th>
                    <th>Início</th>
                    <th>Fim</th>
                    <th>Status</th>
                    <th>Observação</th>
                  </tr>
                </thead>
                <tbody>
                  {warranties.map(w => (
                    <tr key={w.id}>
                      <td>{w.products?.name || w.product_name || '-'}</td>
                      <td>{w.serial_number || w.imei || '-'}</td>
                      <td>{w.start_date ? brDate(w.start_date) : '-'}</td>
                      <td>{w.end_date ? brDate(w.end_date) : '-'}</td>
                      <td>{w.status || '-'}</td>
                      <td>{w.notes || '-'}</td>
                    </tr>
                  ))}
                  {!warranties.length && <tr><td colSpan={6} className="text-slate-500">Nenhuma garantia encontrada.</td></tr>}
                </tbody>
              </table>
            </section>
          </div>
        </>
      )}

      {!customer && !loading && (
        <section className="panel">
          <p className="text-slate-400">Selecione um cliente para visualizar o histórico completo.</p>
        </section>
      )}
    </div>
  )
}


function ServiceOrdersPage() {
  const [orders, setOrders] = useState<any[]>([])
  const [customers, setCustomers] = useState<Customer[]>([])
  const [products, setProducts] = useState<Product[]>([])
  const [editingId, setEditingId] = useState<string | null>(null)
  const [search, setSearch] = useState('')
  const [statusFilter, setStatusFilter] = useState('todos')
  const [message, setMessage] = useState('')

  const emptyForm = {
    customer_id: '', customer_name: '', instagram: '', whatsapp: '', device: '',
    reported_defect: '', visual_condition: '', requested_service: '',
    technician: '', priority: 'Normal', estimated_deadline: '',
    estimated_value: '', final_value: '', paid_entry: '',
    payment_method: 'Pix', service_status: 'Recebido',
    internal_notes: '',
    assistance_terms: 'Estou ciente que a assistência técnica não se responsabiliza por dados pessoais que possam ser perdidos durante o reparo. Autorizo o serviço descrito acima.',
    customer_signature: '', product_id: '', product_name: ''
  }

  const [form, setForm] = useState<any>(emptyForm)

  async function load() {
    const user_id = await getUserId()
    const { data: cs } = await supabase.from('customers').select('*').eq('user_id', user_id).order('name')
    const { data: ps } = await supabase.from('products').select('*').eq('user_id', user_id).eq('is_active', true).order('name')
    const { data: os } = await supabase.from('service_orders').select('*, customers(name, phone)').eq('user_id', user_id).order('created_at', { ascending: false })
    setCustomers(cs || [])
    setProducts(ps || [])
    setOrders(os || [])
  }

  useEffect(() => { load() }, [])

  const filteredOrders = orders.filter(o => {
    const q = search.trim().toLowerCase()
    const okSearch = !q || String(o.os_number || '').includes(q) || String(o.customer_name || o.customers?.name || '').toLowerCase().includes(q) || String(o.device || '').toLowerCase().includes(q) || String(o.service_status || '').toLowerCase().includes(q)
    const okStatus = statusFilter === 'todos' || o.service_status === statusFilter
    return okSearch && okStatus
  })

  function fillCustomer(customerId: string) {
    const c = customers.find(x => x.id === customerId)
    setForm({ ...form, customer_id: customerId, customer_name: c?.name || '', whatsapp: c?.phone || form.whatsapp })
  }

  function fillProduct(productId: string) {
    const p = products.find(x => x.id === productId)
    setForm({ ...form, product_id: productId, product_name: p?.name || '', device: p?.name || form.device, estimated_value: form.estimated_value || String(p?.sale_price || ''), final_value: form.final_value || String(p?.sale_price || '') })
  }

  const finalValue = Number(form.final_value || 0)
  const paidEntry = Number(form.paid_entry || 0)
  const remaining = Math.max(0, finalValue - paidEntry)

  async function save(e: React.FormEvent) {
    e.preventDefault()
    const user_id = await getUserId()
    const payload: any = {
      user_id,
      customer_id: form.customer_id || null,
      customer_name: form.customer_name,
      instagram: form.instagram,
      whatsapp: form.whatsapp,
      device: form.device,
      reported_defect: form.reported_defect,
      visual_condition: form.visual_condition,
      requested_service: form.requested_service,
      technician: form.technician,
      priority: form.priority,
      estimated_deadline: form.estimated_deadline || null,
      estimated_value: Number(form.estimated_value || 0),
      final_value: Number(form.final_value || 0),
      paid_entry: Number(form.paid_entry || 0),
      remaining_balance: remaining,
      payment_method: form.payment_method,
      service_status: form.service_status,
      internal_notes: form.internal_notes,
      assistance_terms: form.assistance_terms,
      customer_signature: form.customer_signature,
      photos: '',
      product_id: form.product_id || null,
      product_name: form.product_name || form.device,
      updated_at: new Date().toISOString()
    }

    let saved: any = null
    if (editingId) {
      const { data, error } = await supabase.from('service_orders').update(payload).eq('id', editingId).eq('user_id', user_id).select().single()
      if (error) return setMessage(error.message)
      saved = data
    } else {
      const { data, error } = await supabase.from('service_orders').insert(payload).select().single()
      if (error) return setMessage(error.message)
      saved = data
    }

    await supabase.from('financial_entries').delete().eq('user_id', user_id).eq('service_order_id', saved.id)

    if (paidEntry > 0) {
      await supabase.from('financial_entries').insert({
        user_id, customer_id: form.customer_id || null, service_order_id: saved.id,
        description: `Entrada da ${formatOSNumber(saved.os_number)}`,
        type: 'entrada', payment_method: form.payment_method, amount: paidEntry,
        paid_at: new Date().toISOString()
      })
    }

    if (remaining > 0) {
      await supabase.from('financial_entries').insert({
        user_id, customer_id: form.customer_id || null, service_order_id: saved.id,
        description: `Saldo restante da ${formatOSNumber(saved.os_number)}`,
        type: 'receber', payment_method: form.payment_method, amount: remaining,
        due_date: form.estimated_deadline || null, paid_at: null
      })
    }

    setEditingId(null)
    setForm(emptyForm)
    setMessage(editingId ? 'Ordem de serviço atualizada.' : 'Ordem de serviço criada.')
    await load()
  }

  function editOrder(order: any) {
    setEditingId(order.id)
    setForm({
      customer_id: order.customer_id || '', customer_name: order.customer_name || order.customers?.name || '',
      instagram: order.instagram || '', whatsapp: order.whatsapp || order.customers?.phone || '',
      device: order.device || '', reported_defect: order.reported_defect || '',
      visual_condition: order.visual_condition || '', requested_service: order.requested_service || '',
      technician: order.technician || '', priority: order.priority || 'Normal',
      estimated_deadline: order.estimated_deadline || '', estimated_value: String(order.estimated_value || ''),
      final_value: String(order.final_value || ''), paid_entry: String(order.paid_entry || ''),
      payment_method: order.payment_method || 'Pix', service_status: order.service_status || 'Recebido',
      internal_notes: order.internal_notes || '', assistance_terms: order.assistance_terms || emptyForm.assistance_terms,
      customer_signature: order.customer_signature || '',
      product_id: order.product_id || '', product_name: order.product_name || ''
    })
    window.scrollTo({ top: 0, behavior: 'smooth' })
  }

  async function deleteOrder(order: any) {
    if (!confirm(`Excluir ${formatOSNumber(order.os_number)}?`)) return
    const user_id = await getUserId()
    await supabase.from('financial_entries').delete().eq('user_id', user_id).eq('service_order_id', order.id)
    await supabase.from('service_orders').delete().eq('id', order.id).eq('user_id', user_id)
    await load()
  }

  async function markPaid(order: any) {
    const user_id = await getUserId()
    await supabase.from('service_orders').update({ paid_entry: Number(order.final_value || 0), remaining_balance: 0 }).eq('id', order.id).eq('user_id', user_id)
    await supabase.from('financial_entries').update({ paid_at: new Date().toISOString(), type: 'entrada' }).eq('user_id', user_id).eq('service_order_id', order.id)
    await load()
  }

  async function generatePDF(order: any) {
    const settings = await getStoreSettings()
    const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' })
    const pageW = doc.internal.pageSize.getWidth()
    const pageH = doc.internal.pageSize.getHeight()
    const margin = 12
    const contentW = pageW - margin * 2
    const navy: [number, number, number] = [15, 23, 42]
    const green: [number, number, number] = [16, 185, 129]
    const light: [number, number, number] = [241, 245, 249]
    const border: [number, number, number] = [203, 213, 225]
    const muted: [number, number, number] = [71, 85, 105]

    function safe(value: any) {
      const normalized = String(value ?? '').trim()
      return normalized || '-'
    }

    function lines(value: any, width: number, maxLines = 2) {
      const result = doc.splitTextToSize(safe(value), width) as string[]
      if (result.length <= maxLines) return result
      const clipped = result.slice(0, maxLines)
      const last = clipped[maxLines - 1]
      clipped[maxLines - 1] = `${last.slice(0, Math.max(0, last.length - 3))}...`
      return clipped
    }

    function labelValue(
      label: string,
      value: any,
      x: number,
      y: number,
      width: number,
      maxLines = 1
    ) {
      doc.setFont('helvetica', 'bold')
      doc.setFontSize(7)
      doc.setTextColor(...muted)
      doc.text(label.toUpperCase(), x, y)
      doc.setFont('helvetica', 'normal')
      doc.setFontSize(9)
      doc.setTextColor(...navy)
      doc.text(lines(value, width, maxLines), x, y + 4)
    }

    function sectionTitle(title: string, y: number) {
      doc.setFillColor(...navy)
      doc.roundedRect(margin, y, contentW, 8, 1.5, 1.5, 'F')
      doc.setFont('helvetica', 'bold')
      doc.setFontSize(9)
      doc.setTextColor(255, 255, 255)
      doc.text(title, margin + 4, y + 5.4)
    }

    // Cabeçalho profissional.
    doc.setFillColor(...navy)
    doc.rect(0, 0, pageW, 36, 'F')

    const logo = await imageUrlToDataUrl(settings.logo_url || '')
    let brandX = margin
    if (logo) {
      try {
        const format = logo.startsWith('data:image/jpeg') || logo.startsWith('data:image/jpg') ? 'JPEG' : 'PNG'
        doc.addImage(logo, format, margin, 7, 28, 21)
        brandX = 44
      } catch {}
    }

    doc.setTextColor(255, 255, 255)
    doc.setFont('helvetica', 'bold')
    doc.setFontSize(16)
    doc.text(settings.store_name || 'HOMEshop Assistência Técnica', brandX, 13)
    doc.setFont('helvetica', 'normal')
    doc.setFontSize(7.5)
    doc.text(`CNPJ: ${safe(settings.cnpj)}`, brandX, 19)
    doc.text(`Contato: ${safe(settings.phone || order.whatsapp)}`, brandX, 24)
    doc.text(`Endereço: ${safe(settings.address)}`.slice(0, 78), brandX, 29)

    doc.setFillColor(...green)
    doc.roundedRect(pageW - 65, 7, 53, 22, 2, 2, 'F')
    doc.setTextColor(...navy)
    doc.setFont('helvetica', 'bold')
    doc.setFontSize(9)
    doc.text('ORDEM DE SERVIÇO', pageW - 38.5, 14, { align: 'center' })
    doc.setFontSize(15)
    doc.text(formatOSNumber(order.os_number), pageW - 38.5, 23, { align: 'center' })

    // Identificação.
    let y = 42
    doc.setDrawColor(...border)
    doc.setFillColor(255, 255, 255)
    doc.roundedRect(margin, y, contentW, 31, 2, 2, 'FD')
    labelValue('Cliente', order.customer_name || order.customers?.name, margin + 5, y + 7, 78)
    labelValue('WhatsApp', order.whatsapp || order.customers?.phone, 105, y + 7, 42)
    labelValue('Instagram', order.instagram, 153, y + 7, 40)
    labelValue('Entrada', new Date(order.created_at).toLocaleString('pt-BR'), margin + 5, y + 21, 62)
    labelValue('Técnico responsável', order.technician, 82, y + 21, 48)
    labelValue('Prioridade', order.priority, 136, y + 21, 27)
    labelValue('Status', order.service_status, 168, y + 21, 27)

    // Aparelho e diagnóstico.
    y = 78
    sectionTitle('APARELHO, DIAGNÓSTICO E SERVIÇO', y)
    y += 11
    doc.setFillColor(...light)
    doc.setDrawColor(...border)
    doc.roundedRect(margin, y, contentW, 54, 2, 2, 'FD')

    labelValue('Aparelho', order.device || order.product_name, margin + 5, y + 8, 78, 2)
    labelValue('Prazo estimado', order.estimated_deadline ? brDate(order.estimated_deadline) : '-', 126, y + 8, 66)
    labelValue('Defeito relatado pelo cliente', order.reported_defect, margin + 5, y + 23, 175, 2)
    labelValue('Condição visual', order.visual_condition, margin + 5, y + 38, 83, 2)
    labelValue('Serviço solicitado', order.requested_service, 105, y + 38, 87, 2)

    // Financeiro.
    y = 147
    sectionTitle('RESUMO FINANCEIRO', y)
    y += 11
    doc.setDrawColor(...border)
    doc.setFillColor(255, 255, 255)
    doc.roundedRect(margin, y, contentW, 34, 2, 2, 'FD')

    const boxW = 35
    const boxY = y + 5
    const financial = [
      ['Estimado', money(order.estimated_value || 0)],
      ['Valor final', money(order.final_value || 0)],
      ['Entrada paga', money(order.paid_entry || 0)],
      ['Saldo restante', money(order.remaining_balance || 0)]
    ]

    financial.forEach((item, index) => {
      const x = margin + 5 + index * (boxW + 2)
      doc.setFillColor(index === 3 ? 236 : 248, index === 3 ? 253 : 250, index === 3 ? 245 : 252)
      doc.roundedRect(x, boxY, boxW, 21, 1.5, 1.5, 'F')
      doc.setFont('helvetica', 'bold')
      doc.setFontSize(7)
      doc.setTextColor(...muted)
      doc.text(item[0].toUpperCase(), x + 3, boxY + 6)
      doc.setFontSize(10)
      doc.setTextColor(...navy)
      doc.text(item[1], x + 3, boxY + 15)
    })

    labelValue('Forma de pagamento', order.payment_method, 163, y + 9, 30)
    labelValue('PIX', '41-98464-8144', 163, y + 21, 30)

    // Termos e observações, compactos para permanecer em uma página.
    y = 196
    sectionTitle('TERMOS E OBSERVAÇÕES', y)
    y += 11
    doc.setDrawColor(...border)
    doc.setFillColor(...light)
    doc.roundedRect(margin, y, contentW, 42, 2, 2, 'FD')

    doc.setFont('helvetica', 'bold')
    doc.setFontSize(7)
    doc.setTextColor(...muted)
    doc.text('TERMOS DA ASSISTÊNCIA', margin + 5, y + 7)
    doc.setFont('helvetica', 'normal')
    doc.setFontSize(7.5)
    doc.setTextColor(...navy)
    doc.text(lines(order.assistance_terms, 176, 5), margin + 5, y + 12)

    const internalNotes = safe(order.internal_notes)
    if (internalNotes !== '-') {
      doc.setFont('helvetica', 'bold')
      doc.setFontSize(7)
      doc.setTextColor(...muted)
      doc.text('OBSERVAÇÕES', margin + 5, y + 33)
      doc.setFont('helvetica', 'normal')
      doc.setFontSize(7.5)
      doc.setTextColor(...navy)
      doc.text(lines(internalNotes, 176, 2), margin + 5, y + 38)
    }

    // Assinaturas.
    y = 245
    doc.setDrawColor(...border)
    doc.line(margin + 8, y + 18, 92, y + 18)
    doc.line(118, y + 18, pageW - margin - 8, y + 18)

    doc.setFont('helvetica', 'normal')
    doc.setFontSize(8)
    doc.setTextColor(...navy)
    const signature = safe(order.customer_signature)
    if (signature !== '-') {
      doc.setFont('helvetica', 'italic')
      doc.setFontSize(11)
      doc.text(signature.slice(0, 36), 54, y + 14, { align: 'center' })
    }
    doc.setFont('helvetica', 'normal')
    doc.setFontSize(7.5)
    doc.text('Assinatura do cliente', 54, y + 23, { align: 'center' })
    doc.text('Responsável pela assistência', 154, y + 23, { align: 'center' })

    doc.setFontSize(7)
    doc.setTextColor(...muted)
    doc.text(`Emitido em ${new Date().toLocaleString('pt-BR')}`, margin, pageH - 8)
    doc.text('Documento de controle interno — não fiscal', pageW - margin, pageH - 8, { align: 'right' })

    doc.save(`${formatOSNumber(order.os_number)}.pdf`)
  }

  function sendWhatsapp(order: any) {
    const msg = `Olá ${order.customer_name || ''}, segue sua Ordem de Serviço ${formatOSNumber(order.os_number)}.\n\nAparelho: ${order.device || '-'}\nServiço: ${order.requested_service || '-'}\nStatus: ${order.service_status || '-'}\nValor final: ${money(order.final_value || 0)}\nEntrada paga: ${money(order.paid_entry || 0)}\nSaldo restante: ${money(order.remaining_balance || 0)}\n\nPix: 41-98464-8144\nAbqueila Carmo de Lima\nBanco Itaú`
    openWhatsappNumber(order.whatsapp, msg)
  }

  return (
    <div className="space-y-4">
      <form onSubmit={save} className="panel">
        <div className="flex items-center justify-between gap-3 mb-4">
          <h3>{editingId ? 'Alterar Ordem de Serviço' : 'Nova Ordem de Serviço'}</h3>
          {editingId && <button type="button" className="btn2" onClick={() => { setEditingId(null); setForm(emptyForm) }}>Cancelar edição</button>}
        </div>

        <div className="grid md:grid-cols-4 gap-3">
          <div><label className="label">Cliente cadastrado</label><select className="input" value={form.customer_id} onChange={e => fillCustomer(e.target.value)}><option value="">Selecione ou preencha manual</option>{customers.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}</select></div>
          <div><label className="label">Nome do cliente</label><input className="input" value={form.customer_name} onChange={e => setForm({ ...form, customer_name: e.target.value })} required /></div>
          <div><label className="label">Instagram</label><input className="input" placeholder="@cliente" value={form.instagram} onChange={e => setForm({ ...form, instagram: e.target.value })} /></div>
          <div><label className="label">WhatsApp</label><input className="input" placeholder="(41) 99999-9999" value={form.whatsapp} onChange={e => setForm({ ...form, whatsapp: e.target.value })} /></div>

          <div><label className="label">Produto/aparelho cadastrado</label><select className="input" value={form.product_id} onChange={e => fillProduct(e.target.value)}><option value="">Selecione se existir</option>{products.map(p => <option key={p.id} value={p.id}>{p.name} - {money(p.sale_price || 0)}</option>)}</select></div>
          <div><label className="label">Aparelho</label><input className="input" placeholder="Ex: iPhone 11, Samsung A32" value={form.device} onChange={e => setForm({ ...form, device: e.target.value })} required /></div>
          <div><label className="label">Técnico responsável</label><input className="input" placeholder="Nome do técnico" value={form.technician} onChange={e => setForm({ ...form, technician: e.target.value })} /></div>
          <div><label className="label">Prioridade</label><select className="input" value={form.priority} onChange={e => setForm({ ...form, priority: e.target.value })}><option>Baixa</option><option>Normal</option><option>Alta</option><option>Urgente</option></select></div>

          <div className="md:col-span-2"><label className="label">Defeito relatado pelo cliente</label><input className="input" placeholder="Ex: tela trincada, não carrega, não liga" value={form.reported_defect} onChange={e => setForm({ ...form, reported_defect: e.target.value })} /></div>
          <div className="md:col-span-2"><label className="label">Condição visual do aparelho</label><input className="input" placeholder="Ex: riscos, tampa quebrada, sem marcas" value={form.visual_condition} onChange={e => setForm({ ...form, visual_condition: e.target.value })} /></div>
          <div className="md:col-span-2"><label className="label">Serviço solicitado</label><input className="input" placeholder="Ex: troca de tela, troca de bateria" value={form.requested_service} onChange={e => setForm({ ...form, requested_service: e.target.value })} /></div>
          <div><label className="label">Prazo estimado</label><input className="input" type="date" value={form.estimated_deadline} onChange={e => setForm({ ...form, estimated_deadline: e.target.value })} /></div>
          <div><label className="label">Status do serviço</label><select className="input" value={form.service_status} onChange={e => setForm({ ...form, service_status: e.target.value })}><option>Recebido</option><option>Em análise</option><option>Aguardando peça</option><option>Em manutenção</option><option>Pronto</option><option>Entregue</option><option>Cancelado</option></select></div>

          <div><label className="label">Valor estimado</label><input className="input" type="number" step="0.01" value={form.estimated_value} onChange={e => setForm({ ...form, estimated_value: e.target.value })} /></div>
          <div><label className="label">Valor final</label><input className="input" type="number" step="0.01" value={form.final_value} onChange={e => setForm({ ...form, final_value: e.target.value })} /></div>
          <div><label className="label">Entrada paga</label><input className="input" type="number" step="0.01" value={form.paid_entry} onChange={e => setForm({ ...form, paid_entry: e.target.value })} /></div>
          <div><label className="label">Saldo restante</label><input className="input" value={money(remaining)} disabled /></div>
          <div><label className="label">Forma de pagamento</label><select className="input" value={form.payment_method} onChange={e => setForm({ ...form, payment_method: e.target.value })}><option>Pix</option><option>Dinheiro</option><option>Cartão débito</option><option>Cartão crédito</option><option>Fiado</option></select></div>

          <div className="md:col-span-2"><label className="label">Observações internas</label><textarea className="input min-h-[90px]" value={form.internal_notes} onChange={e => setForm({ ...form, internal_notes: e.target.value })} /></div>
          <div className="md:col-span-3"><label className="label">Termos da assistência</label><textarea className="input min-h-[110px]" value={form.assistance_terms} onChange={e => setForm({ ...form, assistance_terms: e.target.value })} /></div>
          <div><label className="label">Assinatura do cliente</label><textarea className="input min-h-[110px]" placeholder="Digite o nome ou assinatura manual" value={form.customer_signature} onChange={e => setForm({ ...form, customer_signature: e.target.value })} /></div>
        </div>

        <button className="btn mt-4">{editingId ? 'Salvar alterações' : 'Criar ordem de serviço'}</button>
        {message && <p className="mini mt-4">{message}</p>}
      </form>

      <section className="panel">
        <h3>Consultar ordens de serviço</h3>
        <div className="grid md:grid-cols-4 gap-3 mb-4">
          <input className="input md:col-span-2" placeholder="Buscar por OS, cliente, aparelho ou status" value={search} onChange={e => setSearch(e.target.value)} />
          <select className="input" value={statusFilter} onChange={e => setStatusFilter(e.target.value)}><option value="todos">Todos os status</option><option>Recebido</option><option>Em análise</option><option>Aguardando peça</option><option>Em manutenção</option><option>Pronto</option><option>Entregue</option><option>Cancelado</option></select>
          <button className="btn2" onClick={load}>Atualizar</button>
        </div>
        <div className="overflow-auto">
          <table className="w-full text-sm">
            <thead><tr><th>OS</th><th>Entrada</th><th>Cliente</th><th>Aparelho</th><th>Técnico</th><th>Prioridade</th><th>Status</th><th>Final</th><th>Saldo</th><th>Ações</th></tr></thead>
            <tbody>
              {filteredOrders.map(o => (
                <tr key={o.id}>
                  <td>{formatOSNumber(o.os_number)}</td><td>{new Date(o.created_at).toLocaleString('pt-BR')}</td><td>{o.customer_name || o.customers?.name || '-'}</td><td>{o.device}</td><td>{o.technician || '-'}</td><td>{o.priority}</td><td>{o.service_status}</td><td>{money(o.final_value || 0)}</td><td>{money(o.remaining_balance || 0)}</td>
                  <td className="space-x-2 whitespace-nowrap"><button className="btn2" onClick={() => generatePDF(o)}>PDF</button><button className="btn2" onClick={() => sendWhatsapp(o)}>WhatsApp</button><button className="btn2" onClick={() => editOrder(o)}>Alterar</button>{Number(o.remaining_balance || 0) > 0 && <button className="btn2" onClick={() => markPaid(o)}>Pago</button>}<button className="btn-danger" onClick={() => deleteOrder(o)}>Excluir</button></td>
                </tr>
              ))}
              {!filteredOrders.length && <tr><td colSpan={10} className="text-slate-500">Nenhuma ordem encontrada.</td></tr>}
            </tbody>
          </table>
        </div>
      </section>
    </div>
  )
}


type RomaneioItem = {
  product_id: string
  description: string
  quantity: number
  unit_price: number
}

  async function applyRomaneioStockChange(
    user_id: string,
    romaneioId: string,
    oldItems: RomaneioItem[],
    newItems: RomaneioItem[],
    oldReleased: boolean,
    newReleased: boolean
  ) {
    const oldMap = new Map<string, number>()
    const newMap = new Map<string, number>()

    for (const item of oldItems || []) {
      if (!item.product_id) continue
      oldMap.set(item.product_id, (oldMap.get(item.product_id) || 0) + Number(item.quantity || 0))
    }
    for (const item of newItems || []) {
      if (!item.product_id) continue
      newMap.set(item.product_id, (newMap.get(item.product_id) || 0) + Number(item.quantity || 0))
    }

    const ids = Array.from(new Set([...oldMap.keys(), ...newMap.keys()]))
    if (!ids.length) return null

    const delta = new Map<string, number>()
    for (const id of ids) {
      const oldQty = oldReleased ? (oldMap.get(id) || 0) : 0
      const newQty = newReleased ? (newMap.get(id) || 0) : 0
      const change = newQty - oldQty
      if (change) delta.set(id, change)
    }

    if (!delta.size) return null

    const { data: currentProducts, error: productsError } = await supabase
      .from('products')
      .select('id, name, stock')
      .eq('user_id', user_id)
      .in('id', Array.from(delta.keys()))

    if (productsError) return productsError.message

    const byId = new Map((currentProducts || []).map((p: any) => [p.id, p]))
    for (const [id, change] of delta) {
      const product: any = byId.get(id)
      if (!product) return `Produto do romaneio não encontrado.`
      if (change > 0 && Number(product.stock || 0) < change) {
        return `Estoque insuficiente para ${product.name}. Disponível: ${product.stock}. Necessário: ${change}.`
      }
    }

    const applied: Array<{ id: string; change: number }> = []

    for (const [id, change] of delta) {
      const product: any = byId.get(id)
      const nextStock = Number(product.stock || 0) - change
      const { error: updateError } = await supabase
        .from('products')
        .update({ stock: nextStock })
        .eq('id', id)
        .eq('user_id', user_id)

      if (updateError) {
        for (const done of applied.reverse()) {
          const original = byId.get(done.id) as any
          await supabase.from('products').update({ stock: Number(original.stock || 0) }).eq('id', done.id).eq('user_id', user_id)
        }
        return updateError.message
      }

      const { error: movementError } = await supabase.from('stock_movements').insert({
        user_id,
        product_id: id,
        movement_type: change > 0 ? 'saida_romaneio' : 'entrada_estorno_romaneio',
        quantity: -change,
        reason: `Romaneio ${romaneioId}`
      })

      if (movementError) {
        await supabase.from('products').update({ stock: Number(product.stock || 0) }).eq('id', id).eq('user_id', user_id)
        for (const done of applied.reverse()) {
          const original = byId.get(done.id) as any
          await supabase.from('products').update({ stock: Number(original.stock || 0) }).eq('id', done.id).eq('user_id', user_id)
        }
        return movementError.message
      }

      applied.push({ id, change })
    }

    return null
  }


function RomaneiosPage({ setPageFromRomaneio }: { setPageFromRomaneio?: (p: Page) => void }) {
  const [romaneios, setRomaneios] = useState<any[]>([])
  const [customers, setCustomers] = useState<Customer[]>([])
  const [products, setProducts] = useState<Product[]>([])
  const [editingId, setEditingId] = useState<string | null>(null)
  const [message, setMessage] = useState('')
  const [search, setSearch] = useState('')

  const emptyForm = {
    customer_id: '',
    customer_name: '',
    instagram: '',
    whatsapp: '',
    purchase_date: today(),
    payment_status: 'Pendente',
    delivery_status: 'Pendente',
    payment_method: 'Pix',
    notes: ''
  }

  const [form, setForm] = useState<any>(emptyForm)
  const [items, setItems] = useState<RomaneioItem[]>([{ product_id: '', description: '', quantity: 1, unit_price: 0 }])

  async function reconcileReleasedRomaneios(user_id: string, rows: any[]) {
    const released = (rows || []).filter(r => r.payment_status === 'Pago' && r.delivery_status === 'Entregue')
    for (const r of released) {
      const { data: existingMovement } = await supabase
        .from('stock_movements')
        .select('id')
        .eq('user_id', user_id)
        .eq('movement_type', 'saida_romaneio')
        .eq('reason', `Romaneio ${r.id}`)
        .limit(1)

      if (existingMovement?.length) continue

      const items = Array.isArray(r.items) ? r.items : []
      const stockError = await applyRomaneioStockChange(user_id, r.id, [], items, false, true)
      if (stockError) setMessage(stockError)
    }
  }

  async function load() {
    const user_id = await getUserId()

    const { data: cs } = await supabase
      .from('customers')
      .select('*')
      .eq('user_id', user_id)
      .order('name')
    setCustomers(cs || [])

    const { data: ps } = await supabase
      .from('products')
      .select('*')
      .eq('user_id', user_id)
      .eq('is_active', true)
      .order('name')
    setProducts(ps || [])

    const { data: rs, error } = await supabase
      .from('romaneios')
      .select('*, customers(name, phone)')
      .eq('user_id', user_id)
      .order('created_at', { ascending: false })

    if (error) setMessage(error.message)
    if (!error && rs?.length) await reconcileReleasedRomaneios(user_id, rs)
    setRomaneios(rs || [])
  }

  useEffect(() => { load() }, [])

  const total = items.reduce((acc, item) => acc + Number(item.quantity || 0) * Number(item.unit_price || 0), 0)

  function selectCustomer(customerId: string) {
    const c: any = customers.find(x => x.id === customerId)
    setForm({
      ...form,
      customer_id: customerId,
      customer_name: c?.name || '',
      instagram: c?.instagram || c?.notes?.match(/@[\w._-]+/)?.[0] || form.instagram,
      whatsapp: c?.phone || form.whatsapp
    })
  }

  async function createQuickCustomer() {
    if (!form.customer_name) {
      alert('Digite o nome do cliente antes de cadastrar.')
      return
    }

    const user_id = await getUserId()
    const { data, error } = await supabase
      .from('customers')
      .insert({
        user_id,
        name: form.customer_name,
        phone: form.whatsapp,
        notes: form.instagram ? `Instagram: ${form.instagram}` : ''
      })
      .select()
      .single()

    if (error) return setMessage(error.message)

    setForm({ ...form, customer_id: data.id })
    await load()
    setMessage('Cliente cadastrado e selecionado.')
  }

  function updateItem(index: number, data: Partial<RomaneioItem>) {
    setItems(current => current.map((item, i) => i === index ? { ...item, ...data } : item))
  }

  function selectProduct(index: number, productId: string) {
    const p = products.find(x => x.id === productId)
    updateItem(index, {
      product_id: productId,
      description: p?.name || '',
      unit_price: Number(p?.sale_price || 0)
    })
  }

  function addItem() {
    setItems(current => [...current, { product_id: '', description: '', quantity: 1, unit_price: 0 }])
  }

  function removeItem(index: number) {
    setItems(current => current.length === 1 ? current : current.filter((_, i) => i !== index))
  }

  async function save(e: React.FormEvent) {
    e.preventDefault()
    const user_id = await getUserId()

    let previousRomaneio: any = null
    if (editingId) {
      const { data: previous, error: previousError } = await supabase
        .from('romaneios')
        .select('*')
        .eq('id', editingId)
        .eq('user_id', user_id)
        .maybeSingle()
      if (previousError) return setMessage(previousError.message)
      previousRomaneio = previous
    }

    const payload = {
      user_id,
      customer_id: form.customer_id || null,
      customer_name: form.customer_name,
      instagram: form.instagram,
      whatsapp: form.whatsapp,
      purchase_date: form.purchase_date || today(),
      payment_status: form.payment_status,
      delivery_status: form.delivery_status,
      payment_method: form.payment_method,
      notes: form.notes,
      total,
      items
    }

    let saved: any = null

    if (editingId) {
      const { data, error } = await supabase
        .from('romaneios')
        .update(payload)
        .eq('id', editingId)
        .eq('user_id', user_id)
        .select()
        .single()

      if (error) return setMessage(error.message)
      saved = data
    } else {
      const { data, error } = await supabase
        .from('romaneios')
        .insert(payload)
        .select()
        .single()

      if (error) return setMessage(error.message)
      saved = data
    }

    const oldItems = Array.isArray(previousRomaneio?.items) ? previousRomaneio.items : []
    const oldReleased = previousRomaneio
      ? previousRomaneio.payment_status === 'Pago' && previousRomaneio.delivery_status === 'Entregue'
      : false
    const newReleased = form.payment_status === 'Pago' && form.delivery_status === 'Entregue'

    const stockError = await applyRomaneioStockChange(
      user_id,
      saved.id,
      oldItems,
      items,
      oldReleased,
      newReleased
    )
    if (stockError) {
      // Não deixa o romaneio parecer concluído se a baixa de estoque falhou.
      await supabase.from('romaneios').delete().eq('id', saved.id).eq('user_id', user_id)
      if (editingId && previousRomaneio) {
        await supabase.from('romaneios').insert(previousRomaneio)
      }
      return setMessage(stockError)
    }

    await supabase
      .from('financial_entries')
      .delete()
      .eq('user_id', user_id)
      .eq('romaneio_id', saved.id)

    await supabase.from('financial_entries').insert({
      user_id,
      customer_id: form.customer_id || null,
      romaneio_id: saved.id,
      description: `Romaneio ${saved.romaneio_number ? String(saved.romaneio_number).padStart(6, '0') : saved.id.slice(0, 8)}`,
      type: form.payment_status === 'Pago' ? 'entrada' : 'receber',
      payment_method: form.payment_method,
      amount: total,
      due_date: form.payment_status === 'Pago' ? null : form.purchase_date,
      paid_at: form.payment_status === 'Pago' ? new Date().toISOString() : null
    })

    setEditingId(null)
    setForm(emptyForm)
    setItems([{ product_id: '', description: '', quantity: 1, unit_price: 0 }])
    setMessage(editingId ? 'Romaneio alterado com sucesso.' : 'Romaneio criado com sucesso.')
    await load()
  }

  function editRomaneio(r: any) {
    setEditingId(r.id)
    setForm({
      customer_id: r.customer_id || '',
      customer_name: r.customer_name || r.customers?.name || '',
      instagram: r.instagram || '',
      whatsapp: r.whatsapp || r.customers?.phone || '',
      purchase_date: r.purchase_date || today(),
      payment_status: r.payment_status || 'Pendente',
      delivery_status: r.delivery_status || 'Pendente',
      payment_method: r.payment_method || 'Pix',
      notes: r.notes || ''
    })
    setItems(Array.isArray(r.items) && r.items.length ? r.items : [{ product_id: '', description: '', quantity: 1, unit_price: 0 }])
    window.scrollTo({ top: 0, behavior: 'smooth' })
  }

  async function deleteRomaneio(r: any) {
    if (!confirm('Deseja excluir este romaneio?')) return
    const user_id = await getUserId()

    await supabase.from('financial_entries').delete().eq('user_id', user_id).eq('romaneio_id', r.id)

    const { error } = await supabase
      .from('romaneios')
      .delete()
      .eq('id', r.id)
      .eq('user_id', user_id)

    if (error) return setMessage(error.message)
    setMessage('Romaneio excluído.')
    await load()
  }

  async function generatePDF(r: any) {
    const settings = await getStoreSettings()
    const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' })
    const pageW = doc.internal.pageSize.getWidth()
    const pageH = doc.internal.pageSize.getHeight()
    const margin = 12
    const contentW = pageW - margin * 2
    const navy: [number, number, number] = [15, 23, 42]
    const green: [number, number, number] = [16, 185, 129]
    const light: [number, number, number] = [241, 245, 249]
    const border: [number, number, number] = [203, 213, 225]
    const muted: [number, number, number] = [71, 85, 105]

    function safe(value: any) {
      const text = String(value ?? '').trim()
      return text || '-'
    }

    function clip(value: any, width: number, maxLines = 1) {
      const result = doc.splitTextToSize(safe(value), width) as string[]
      if (result.length <= maxLines) return result
      const output = result.slice(0, maxLines)
      output[maxLines - 1] = `${output[maxLines - 1].slice(0, -3)}...`
      return output
    }

    doc.setFillColor(...navy)
    doc.rect(0, 0, pageW, 37, 'F')

    const logo = await imageUrlToDataUrl(settings.logo_url || '')
    let brandX = margin
    if (logo) {
      try {
        const format = logo.startsWith('data:image/jpeg') || logo.startsWith('data:image/jpg') ? 'JPEG' : 'PNG'
        doc.addImage(logo, format, margin, 7, 29, 22)
        brandX = 45
      } catch {}
    }

    doc.setFont('helvetica', 'bold')
    doc.setFontSize(16)
    doc.setTextColor(255, 255, 255)
    doc.text(settings.store_name || 'HOMEshop', brandX, 14)
    doc.setFont('helvetica', 'normal')
    doc.setFontSize(7.5)
    doc.text(`CNPJ: ${safe(settings.cnpj)}`, brandX, 20)
    doc.text(`Contato: ${safe(settings.phone)}`, brandX, 25)
    doc.text(`Endereço: ${safe(settings.address)}`.slice(0, 78), brandX, 30)

    doc.setFillColor(...green)
    doc.roundedRect(pageW - 61, 8, 49, 21, 2, 2, 'F')
    doc.setTextColor(...navy)
    doc.setFont('helvetica', 'bold')
    doc.setFontSize(10)
    doc.text('ROMANEIO', pageW - 36.5, 16, { align: 'center' })
    doc.setFontSize(8)
    doc.text(`#${String(r.id || '').slice(0, 8).toUpperCase()}`, pageW - 36.5, 23, { align: 'center' })

    let y = 43
    doc.setDrawColor(...border)
    doc.setFillColor(...light)
    doc.roundedRect(margin, y, contentW, 28, 2, 2, 'FD')

    const customerName = r.customer_name || r.customers?.name || '-'
    const info = [
      ['CLIENTE', customerName, margin + 5, y + 7, 77],
      ['CONTATO', r.whatsapp, 104, y + 7, 42],
      ['INSTAGRAM', r.instagram, 151, y + 7, 42],
      ['DATA', brDate(r.purchase_date || r.created_at), margin + 5, y + 19, 50],
      ['PAGAMENTO', r.payment_method || 'Pix', 74, y + 19, 48],
      ['ENTREGA', r.delivery_status || 'Pendente', 128, y + 19, 65]
    ]

    info.forEach(([label, value, x, yy, width]: any) => {
      doc.setFont('helvetica', 'bold')
      doc.setFontSize(6.8)
      doc.setTextColor(...muted)
      doc.text(label, x, yy)
      doc.setFont('helvetica', 'normal')
      doc.setFontSize(8.5)
      doc.setTextColor(...navy)
      doc.text(clip(value, width, 1), x, yy + 4)
    })

    y = 78
    const tableX = margin
    const tableW = contentW
    const headerH = 9
    const rowH = 9
    const maxRows = 14
    const colQty = 18
    const colDesc = 91
    const colUnit = 36
    const colTotal = tableW - colQty - colDesc - colUnit
    const x1 = tableX + colQty
    const x2 = x1 + colDesc
    const x3 = x2 + colUnit
    const x4 = tableX + tableW

    doc.setFillColor(...navy)
    doc.roundedRect(tableX, y, tableW, headerH, 1.5, 1.5, 'F')
    doc.setTextColor(255, 255, 255)
    doc.setFont('helvetica', 'bold')
    doc.setFontSize(8)
    doc.text('QTD', tableX + colQty / 2, y + 6, { align: 'center' })
    doc.text('DESCRIÇÃO DO PRODUTO / SERVIÇO', x1 + 4, y + 6)
    doc.text('V. UNITÁRIO', x2 + colUnit / 2, y + 6, { align: 'center' })
    doc.text('TOTAL', x3 + colTotal / 2, y + 6, { align: 'center' })

    y += headerH
    const pdfItems = Array.isArray(r.items) ? r.items.slice(0, maxRows) : []

    for (let i = 0; i < maxRows; i++) {
      const item = pdfItems[i]
      doc.setFillColor(i % 2 === 0 ? 255 : 248, i % 2 === 0 ? 255 : 250, i % 2 === 0 ? 255 : 252)
      doc.rect(tableX, y, tableW, rowH, 'F')
      doc.setDrawColor(...border)
      doc.rect(tableX, y, tableW, rowH)
      doc.line(x1, y, x1, y + rowH)
      doc.line(x2, y, x2, y + rowH)
      doc.line(x3, y, x3, y + rowH)

      if (item) {
        const quantity = Number(item.quantity || 0)
        const unit = Number(item.unit_price || 0)
        const total = quantity * unit

        doc.setTextColor(...navy)
        doc.setFont('helvetica', 'normal')
        doc.setFontSize(8)
        doc.text(String(quantity), tableX + colQty / 2, y + 5.8, { align: 'center' })
        doc.text(clip(item.description, colDesc - 8, 1), x1 + 4, y + 5.8)
        doc.text(money(unit), x3 - 3, y + 5.8, { align: 'right' })
        doc.text(money(total), x4 - 3, y + 5.8, { align: 'right' })
      }
      y += rowH
    }

    // Rodapé de pagamento e total.
    y += 7
    doc.setFillColor(...light)
    doc.setDrawColor(...border)
    doc.roundedRect(margin, y, 105, 39, 2, 2, 'FD')

    doc.setFont('helvetica', 'bold')
    doc.setFontSize(8)
    doc.setTextColor(...muted)
    doc.text('PAGAMENTO VIA PIX', margin + 5, y + 8)
    doc.setFontSize(11)
    doc.setTextColor(...navy)
    doc.text('41-98464-8144', margin + 5, y + 16)
    doc.setFont('helvetica', 'normal')
    doc.setFontSize(8)
    doc.text('Abqueila Carmo de Lima', margin + 5, y + 23)
    doc.text('Banco Itaú', margin + 5, y + 29)

    const statusPago = r.payment_status === 'Pago' ? 'PAGO' : 'PENDENTE'
    doc.setFont('helvetica', 'bold')
    doc.setFontSize(8)
    doc.setTextColor(...muted)
    doc.text(`STATUS: ${statusPago}`, margin + 62, y + 16)
    doc.text(`ENTREGA: ${safe(r.delivery_status)}`, margin + 62, y + 24)

    doc.setFillColor(...green)
    doc.roundedRect(124, y, pageW - margin - 124, 39, 2, 2, 'F')
    doc.setTextColor(...navy)
    doc.setFont('helvetica', 'bold')
    doc.setFontSize(9)
    doc.text('VALOR TOTAL', 129, y + 10)
    doc.setFontSize(19)
    doc.text(money(r.total || 0), pageW - margin - 5, y + 25, { align: 'right' })

    doc.setFont('helvetica', 'normal')
    doc.setFontSize(7)
    doc.setTextColor(...muted)
    doc.text(`Emitido em ${new Date().toLocaleString('pt-BR')}`, margin, pageH - 8)
    doc.text('Romaneio de controle interno — não fiscal', pageW - margin, pageH - 8, { align: 'right' })

    doc.save(`romaneio-${customerName}-${String(r.id || '').slice(0, 6)}.pdf`)
  }

  function sendWhatsapp(r: any) {
    const itemList = Array.isArray(r.items)
      ? r.items.map((i: any) => `• ${i.quantity}x ${i.description} - ${money(Number(i.quantity || 0) * Number(i.unit_price || 0))}`).join('\n')
      : ''

    const msg =
      `Olá ${r.customer_name || ''}, segue seu romaneio:\n\n` +
      `${itemList}\n\n` +
      `Total: ${money(r.total || 0)}\n` +
      `Pix: 41-98464-8144\n` +
      `Abqueila Carmo de Lima\n` +
      `Banco Itaú`

    openWhatsappNumber(r.whatsapp, msg)
  }

  function goHistory(customerId: string | null) {
    if (!customerId) return
    localStorage.setItem('selected_customer_history_id', customerId)
    setPageFromRomaneio?.('historico_cliente')
  }

  const filtered = romaneios.filter(r => {
    const q = search.trim().toLowerCase()
    return !q ||
      String(r.customer_name || r.customers?.name || '').toLowerCase().includes(q) ||
      String(r.instagram || '').toLowerCase().includes(q) ||
      String(r.whatsapp || '').toLowerCase().includes(q)
  })

  return (
    <div className="space-y-4">
      <form onSubmit={save} className="panel">
        <div className="flex items-center justify-between gap-3 mb-4">
          <h3>{editingId ? 'Alterar romaneio' : 'Novo romaneio'}</h3>
          {editingId && <button type="button" className="btn2" onClick={() => { setEditingId(null); setForm(emptyForm); setItems([{ product_id: '', description: '', quantity: 1, unit_price: 0 }]) }}>Cancelar edição</button>}
        </div>

        <div className="grid md:grid-cols-4 gap-3">
          <div>
            <label className="label">Cliente cadastrado</label>
            <select className="input" value={form.customer_id} onChange={e => selectCustomer(e.target.value)}>
              <option value="">Selecione ou cadastre na hora</option>
              {customers.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
            </select>
          </div>

          <div>
            <label className="label">Nome do cliente</label>
            <input className="input" value={form.customer_name} onChange={e => setForm({ ...form, customer_name: e.target.value })} required />
          </div>

          <div>
            <label className="label">Instagram</label>
            <input className="input" value={form.instagram} onChange={e => setForm({ ...form, instagram: e.target.value })} placeholder="@cliente" />
          </div>

          <div>
            <label className="label">Contato / WhatsApp</label>
            <input className="input" value={form.whatsapp} onChange={e => setForm({ ...form, whatsapp: e.target.value })} placeholder="(41) 99999-9999" />
          </div>

          <div>
            <label className="label">Data da compra</label>
            <input className="input" type="date" value={form.purchase_date} onChange={e => setForm({ ...form, purchase_date: e.target.value })} />
          </div>

          <div>
            <label className="label">Pagamento</label>
            <select className="input" value={form.payment_status} onChange={e => setForm({ ...form, payment_status: e.target.value })}>
              <option>Pendente</option>
              <option>Pago</option>
            </select>
          </div>

          <div>
            <label className="label">Entrega</label>
            <select className="input" value={form.delivery_status} onChange={e => setForm({ ...form, delivery_status: e.target.value })}>
              <option>Pendente</option>
              <option>Entregue</option>
            </select>
          </div>

          <div>
            <label className="label">Forma</label>
            <select className="input" value={form.payment_method} onChange={e => setForm({ ...form, payment_method: e.target.value })}>
              <option>Pix</option>
              <option>Dinheiro</option>
              <option>Cartão débito</option>
              <option>Cartão crédito</option>
              <option>Fiado</option>
            </select>
          </div>
        </div>

        {!form.customer_id && form.customer_name && (
          <button type="button" className="btn2 mt-3" onClick={createQuickCustomer}>
            Cadastrar cliente agora
          </button>
        )}

        <section className="mt-5">
          <h3>Produtos do romaneio</h3>
          <div className="space-y-3">
            {items.map((item, index) => (
              <div key={index} className="grid md:grid-cols-6 gap-3 mini">
                <div>
                  <label className="label">Produto cadastrado</label>
                  <select className="input" value={item.product_id} onChange={e => selectProduct(index, e.target.value)}>
                    <option value="">Selecionar</option>
                    {products.map(p => <option key={p.id} value={p.id}>{p.name} - {money(p.sale_price || 0)}</option>)}
                  </select>
                </div>

                <div className="md:col-span-2">
                  <label className="label">Descrição do produto</label>
                  <input className="input" value={item.description} onChange={e => updateItem(index, { description: e.target.value })} required />
                </div>

                <div>
                  <label className="label">Quantidade</label>
                  <input className="input" type="number" value={item.quantity || ''} onChange={e => updateItem(index, { quantity: Number(e.target.value || 0) })} required />
                </div>

                <div>
                  <label className="label">V. Unit</label>
                  <input className="input" type="number" step="0.01" value={item.unit_price || ''} onChange={e => updateItem(index, { unit_price: Number(e.target.value || 0) })} required />
                </div>

                <div>
                  <label className="label">Total</label>
                  <div className="input">{money(Number(item.quantity || 0) * Number(item.unit_price || 0))}</div>
                </div>

                <div>
                  <button type="button" className="btn-danger" onClick={() => removeItem(index)}>Remover</button>
                </div>
              </div>
            ))}
          </div>

          <button type="button" className="btn2 mt-3" onClick={addItem}>Adicionar mais produto</button>
        </section>

        <div className="grid md:grid-cols-3 gap-4 mt-5">
          <div className="mini">
            <p className="text-slate-400">Pix</p>
            <strong>41-98464-8144</strong>
            <p>Abqueila Carmo de Lima</p>
            <p>Banco Itaú</p>
          </div>

          <div className="mini">
            <p className="text-slate-400">Total</p>
            <strong className="text-2xl">{money(total)}</strong>
          </div>

          <div>
            <label className="label">Observações</label>
            <textarea className="input min-h-[95px]" value={form.notes} onChange={e => setForm({ ...form, notes: e.target.value })} />
          </div>
        </div>

        <button className="btn mt-4">{editingId ? 'Salvar alterações' : 'Criar romaneio'}</button>
        {message && <p className="mini mt-4">{message}</p>}
      </form>

      <section className="panel">
        <h3>Romaneios criados</h3>
        <input className="input mb-4" placeholder="Buscar por nome, Instagram ou contato" value={search} onChange={e => setSearch(e.target.value)} />

        <div className="overflow-auto">
          <table className="w-full text-sm">
            <thead>
              <tr>
                <th>Nome</th>
                <th>Instagram</th>
                <th>Contato</th>
                <th>Produto</th>
                <th>Data cadastro</th>
                <th>Total</th>
                <th>Ações</th>
              </tr>
            </thead>
            <tbody>
              {filtered.map(r => (
                <tr key={r.id}>
                  <td>
                    <button className="text-emerald-300 hover:underline" onClick={() => goHistory(r.customer_id)}>
                      {r.customer_name || r.customers?.name || '-'}
                    </button>
                  </td>
                  <td>{r.instagram || '-'}</td>
                  <td>{r.whatsapp || '-'}</td>
                  <td>{Array.isArray(r.items) ? r.items.map((i: any) => i.description).join(', ') : '-'}</td>
                  <td>{new Date(r.created_at).toLocaleString('pt-BR')}</td>
                  <td>{money(r.total || 0)}</td>
                  <td className="space-x-2 whitespace-nowrap">
                    <button className="btn2" onClick={() => generatePDF(r)}>PDF</button>
                    <button className="btn2" onClick={() => sendWhatsapp(r)}>WhatsApp</button>
                    <button className="btn2" onClick={() => editRomaneio(r)}>Alterar</button>
                    <button className="btn-danger" onClick={() => deleteRomaneio(r)}>Excluir</button>
                  </td>
                </tr>
              ))}
              {!filtered.length && <tr><td colSpan={7} className="text-slate-500">Nenhum romaneio criado.</td></tr>}
            </tbody>
          </table>
        </div>
      </section>
    </div>
  )
}

function App() {
  const [session, setSession] = useState<any>(null)
  const [page, setPage] = useState<Page>('dashboard')
  const [menuCollapsed, setMenuCollapsed] = useState(false)
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false)
  const [storeName, setStoreName] = useState('Minha Loja')
  const [loading, setLoading] = useState(true)

  useEffect(() => {
    supabase.auth.getSession().then(({ data }) => {
      setSession(data.session)
      setLoading(false)
    })
    const { data: listener } = supabase.auth.onAuthStateChange((_event, session) => setSession(session))
    return () => listener.subscription.unsubscribe()
  }, [])

  useEffect(() => {
    if (!session) return

    let mounted = true

    async function loadStoreName() {
      const settings = await getStoreSettings()
      if (!mounted) return

      const name = String(settings.store_name || '').trim() || 'Minha Loja'
      setStoreName(name)
      document.title = name
    }

    function handleSettingsUpdated(event: Event) {
      const customEvent = event as CustomEvent<{ store_name?: string }>
      const name = String(customEvent.detail?.store_name || '').trim() || 'Minha Loja'
      setStoreName(name)
      document.title = name
    }

    loadStoreName()
    window.addEventListener('store-settings-updated', handleSettingsUpdated)

    return () => {
      mounted = false
      window.removeEventListener('store-settings-updated', handleSettingsUpdated)
    }
  }, [session])

  if (loading) return <main className="min-h-screen bg-slate-950 text-white flex items-center justify-center">Carregando...</main>
  if (!session) return <Login />

  const titles: Record<Page, string> = {
    dashboard: 'Dashboard',
    caixa: 'Caixa',
    pdv: 'PDV',
    ordens: 'Ordens de Serviço',
    financeiro: 'Financeiro',
    relatorios: 'Relatórios',
    produtos: 'Produtos',
    clientes: 'Clientes',
    romaneios: 'Romaneios',
    ordens_servico: 'Ordens de Serviço',
    historico_cliente: 'Histórico do Cliente',
    configuracoes: 'Configurações'
  }

  return (
    <div className="flex min-h-screen w-full overflow-x-hidden bg-slate-950 text-slate-100">
      <Sidebar
        page={page}
        setPage={setPage}
        collapsed={menuCollapsed}
        setCollapsed={setMenuCollapsed}
        mobileOpen={mobileMenuOpen}
        setMobileOpen={setMobileMenuOpen}
        storeName={storeName}
      />
      <main className="min-w-0 flex-1 overflow-x-hidden">
        <Header title={titles[page]} onOpenMenu={() => setMobileMenuOpen(true)} />
        <div className="w-full max-w-full p-3 sm:p-4 lg:p-6">
          {page === 'dashboard' && <Dashboard />}
          {page === 'caixa' && <CashPage />}
          {page === 'pdv' && <PDVPage />}
          {page === 'ordens' && <ServiceOrdersPage />}
          {page === 'financeiro' && <FinancePage />}
          {page === 'relatorios' && <ReportsPage />}
          {page === 'produtos' && <ProductsPage />}
          {page === 'clientes' && <CustomersPage />}
          {page === 'romaneios' && <RomaneiosPage setPageFromRomaneio={setPage} />}
          {page === 'ordens_servico' && <ServiceOrdersPage />}
          {page === 'historico_cliente' && <CustomerHistoryPage />}
          {page === 'configuracoes' && <SettingsPage />}
        </div>
      </main>
    </div>
  )
}

createRoot(document.getElementById('root')!).render(<App />)
