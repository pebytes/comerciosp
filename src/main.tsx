import React, { useEffect, useMemo, useRef, useState } from 'react'
import { createRoot } from 'react-dom/client'
import jsPDF from 'jspdf'
import * as XLSX from 'xlsx'
import {
  Banknote, BarChart3, CalendarCheck, Download, Home, LogOut, Menu, Package, PenLine,
  Receipt, FileText, Save, Search, Settings, ShoppingCart, Trash2, Upload, UserRound, Wrench, ClipboardList, X,
  TrendingUp, Wallet, ShieldCheck, AlertTriangle, Percent, Truck, Calculator, Boxes, Palette, Layers
} from 'lucide-react'
import { supabase } from './lib/supabase'
import { montarCsvProdutos, lerLinhasPlanilha, mapearColunas, parseNumeroPlanilha, parseAtivoPlanilha } from './lib/planilha'
import { LineChart, BarChart, DonutChart, HBarChart, KpiCard, Legenda } from './lib/charts'
import CvOrcamentos from './cv/CvOrcamentos'
import CvOsProducao from './cv/CvOsProducao'
import CvKanban from './cv/CvKanban'
import CvEntregas from './cv/CvEntregas'
import CvPrecificacao from './cv/CvPrecificacao'
import CvMateriais from './cv/CvMateriais'
import PortalTerceiro from './cv/PortalTerceiro'
import './styles.css'

type Page = 'dashboard' | 'caixa' | 'pdv' | 'ordens' | 'financeiro' | 'relatorios' | 'produtos' | 'clientes' | 'romaneios' | 'ordens_servico' | 'historico_cliente' | 'configuracoes' | 'fiscal' | 'seguranca' | 'cv_orcamentos' | 'cv_os' | 'cv_kanban' | 'cv_entregas' | 'cv_precificacao' | 'cv_materiais'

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
  validade?: string | null
  ncm?: string | null
}

type Customer = {
  id?: string
  user_id?: string
  name: string
  company?: string | null
  document: string | null
  phone: string | null
  email?: string | null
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
  is_active: true,
  validade: '',
  ncm: ''
}

// Categorias de lançamento financeiro (DRE simplificado)
const CATEGORIAS_FINANCEIRO = [
  'Receita de vendas',
  'Receita de serviços',
  'A receber (fiado)',
  'A pagar',
  'Custo de mercadoria',
  'Aluguel',
  'Energia',
  'Água',
  'Internet/Telefone',
  'Folha de pagamento',
  'Impostos',
  'Manutenção',
  'Marketing',
  'Transporte/Frete',
  'Embalagens',
  'Movimentação de caixa',
  'Diversos'
]

type UserRole = 'admin' | 'gerente' | 'vendedor' | 'estoquista'

const ROLE_LABEL: Record<UserRole, string> = {
  admin: 'Administrador',
  gerente: 'Gerente',
  vendedor: 'Vendedor',
  estoquista: 'Estoquista'
}

// Páginas permitidas por papel (admin e gerente veem tudo)
const ROLE_PAGES: Record<UserRole, Page[] | null> = {
  admin: null,
  gerente: null,
  vendedor: ['dashboard', 'pdv', 'ordens', 'ordens_servico', 'clientes', 'historico_cliente', 'produtos', 'romaneios', 'cv_orcamentos', 'cv_os', 'cv_kanban', 'cv_entregas', 'cv_precificacao'],
  estoquista: ['dashboard', 'produtos', 'ordens', 'ordens_servico', 'romaneios', 'cv_os', 'cv_kanban', 'cv_materiais']
}

async function getMyRole(): Promise<UserRole> {
  try {
    const email = String(await getUserEmail() || '').toLowerCase()
    if (!email) return 'admin'
    const { data } = await supabase.from('user_roles').select('role').eq('email', email).maybeSingle()
    const r = String(data?.role || 'admin')
    return (r === 'admin' || r === 'gerente' || r === 'vendedor' || r === 'estoquista') ? r as UserRole : 'admin'
  } catch {
    return 'admin'
  }
}

// Exporta lançamentos financeiros em CSV contábil (pt-BR, ;-separado, decimal vírgula)
function exportCsvFinanceiro(entries: any[]) {
  const cols = ['Data', 'Descrição', 'Tipo', 'Categoria', 'Forma', 'Cliente/Fornecedor', 'Valor', 'Taxa', 'Status', 'Observações']
  const num = (v: any) => Number(v || 0).toFixed(2).replace('.', ',')
  const linhas = entries.map(e => [
    String(e.paid_at || e.created_at).slice(0, 10).split('-').reverse().join('/'),
    e.description || '',
    e.type || '',
    e.category || 'Diversos',
    e.payment_method || '',
    e.customers?.name || e.suppliers?.name || '',
    num(e.amount),
    num(e.fee),
    e.paid_at ? 'Pago' : 'Aberto',
    e.notes || ''
  ].map(v => `"${String(v).replace(/"/g, '""')}"`).join(';'))
  const csv = '\uFEFF' + [cols.join(';'), ...linhas].join('\r\n')
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8' })
  const a = document.createElement('a')
  a.href = URL.createObjectURL(blob)
  a.download = `lancamentos-financeiros-${today()}.csv`
  a.click()
  URL.revokeObjectURL(a.href)
}

const emptyCustomer: Customer = {
  name: '',
  company: '',
  document: '',
  phone: '',
  email: '',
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
    category: 'Movimentação de caixa',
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
    <main className="min-h-screen bg-gray-100 text-gray-900 flex items-center justify-center p-4 sm:p-6">
      <form onSubmit={signIn} className="w-full max-w-md rounded-3xl border border-gray-200 bg-white p-5 sm:p-8 shadow-2xl">
        <div className="h-14 w-14 rounded-2xl bg-yellow-400 flex items-center justify-center font-black text-gray-900 text-2xl">B</div>
        <h1 className="mt-6 text-2xl sm:text-3xl font-bold">Bazar Eletrônicos</h1>
        <p className="text-gray-500 mt-2">Cada login acessa sua própria loja.</p>
        <label className="label mt-8">E-mail</label>
        <input className="input" value={email} onChange={e => setEmail(e.target.value)} />
        <label className="label mt-4">Senha</label>
        <input className="input" value={password} onChange={e => setPassword(e.target.value)} type="password" />
        {error && <p className="mt-4 rounded-xl bg-red-500/10 p-3 text-sm text-red-500">{error}</p>}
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
  storeName,
  role
}: {
  page: Page
  setPage: (p: Page) => void
  collapsed: boolean
  setCollapsed: (v: boolean) => void
  mobileOpen: boolean
  setMobileOpen: (v: boolean) => void
  storeName: string
  role: UserRole
}) {
  const lojaItems = [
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
    { id: 'fiscal', label: 'Documentos Fiscais', icon: FileText },
    { id: 'seguranca', label: 'Segurança e Perfis', icon: ShieldCheck },
    { id: 'configuracoes', label: 'Configurações', icon: Settings }
  ] as const

  const cvItems = [
    { id: 'cv_orcamentos', label: 'Orçamentos', icon: FileText },
    { id: 'cv_os', label: 'OS Produção', icon: ClipboardList },
    { id: 'cv_kanban', label: 'Kanban Produção', icon: Layers },
    { id: 'cv_entregas', label: 'Entregas / Instalação', icon: Truck },
    { id: 'cv_precificacao', label: 'Precificação', icon: Calculator },
    { id: 'cv_materiais', label: 'Materiais / Estoque', icon: Boxes }
  ] as const

  const permitidas = ROLE_PAGES[role]
  const filterItems = <T extends { id: string }>(items: readonly T[]) =>
    (permitidas ? items.filter(i => permitidas.includes(i.id as Page)) : items) as T[]

  const lojaVisiveis = filterItems(lojaItems)
  const cvVisiveis = filterItems(cvItems)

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

  function renderNavItem(item: { id: string; label: string; icon: any }) {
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
  }

  function renderSection(label: string) {
    if (!showLabels) {
      return <div className="my-2 border-t border-gray-200" />
    }
    return (
      <div className="px-3 pb-1 pt-4">
        <p className="text-[11px] font-extrabold uppercase tracking-[0.14em] text-gray-400">{label}</p>
      </div>
    )
  }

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
          border-r border-gray-200 bg-gray-100 p-4 shadow-2xl transition-all duration-200
          ${mobileOpen ? 'translate-x-0' : ''}
          lg:static lg:z-auto lg:max-w-none lg:translate-x-0 lg:shadow-none
          ${collapsed ? 'lg:w-20' : 'lg:w-72'}
        `}
      >
        <div className="flex items-center justify-between gap-3 px-1 py-3 sm:px-2 sm:py-4">
          <div className="flex min-w-0 items-center gap-3">
            <div className="flex h-11 w-11 shrink-0 items-center justify-center rounded-xl bg-yellow-400 text-2xl font-black text-gray-900">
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
            className="rounded-xl border border-gray-300 p-2 text-gray-500 hover:bg-gray-100 lg:hidden"
            title="Fechar menu"
          >
            <X size={19} />
          </button>

          <button
            type="button"
            onClick={() => setCollapsed(!collapsed)}
            className="hidden rounded-xl border border-gray-300 p-2 text-gray-500 hover:bg-gray-100 lg:inline-flex"
            title={collapsed ? 'Mostrar menu' : 'Ocultar menu'}
          >
            <Menu size={18} />
          </button>
        </div>

        <nav className="mt-1 flex-1 overflow-y-auto overflow-x-hidden pr-1">
          {lojaVisiveis.length > 0 && (
            <div className="space-y-1">
              {renderSection('Loja')}
              {lojaVisiveis.map(renderNavItem)}
            </div>
          )}

          {cvVisiveis.length > 0 && (
            <div className="mt-2 space-y-1">
              {renderSection('Comunicação visual')}
              {cvVisiveis.map(renderNavItem)}
            </div>
          )}
        </nav>

        <a
          href="/portal"
          target="_blank"
          rel="noreferrer"
          className={`nav mt-3 text-gray-600 ${collapsed ? 'lg:justify-center lg:px-2' : ''}`}
          title="Portal do Terceiro"
        >
          <UserRound size={19} className="shrink-0" />
          {showLabels && <span>Portal do Terceiro ↗</span>}
        </a>

        <button
          type="button"
          onClick={logout}
          className={`nav mt-1 text-red-500 ${collapsed ? 'lg:justify-center lg:px-2' : ''}`}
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
    <header className="sticky top-0 z-30 flex min-h-16 items-center gap-3 border-b border-gray-200 bg-white/95 px-3 py-3 backdrop-blur sm:px-4 lg:px-6">
      <button
        type="button"
        onClick={onOpenMenu}
        className="inline-flex h-11 w-11 shrink-0 items-center justify-center rounded-xl border border-gray-300 text-gray-700 hover:bg-gray-100 lg:hidden"
        aria-label="Abrir menu"
      >
        <Menu size={21} />
      </button>

      <h2 className="min-w-0 truncate text-lg font-bold sm:text-xl">{title}</h2>
    </header>
  )
}

function Card({ title, value, icon: Icon }: { title: string, value: string, icon: any }) {
  return <div className="card flex justify-between items-center"><div><p className="text-gray-500 text-sm">{title}</p><strong className="text-2xl">{value}</strong></div><Icon className="text-amber-600" /></div>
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
  const [periodo, setPeriodo] = useState<'7' | '30' | '90'>('30')
  const [loading, setLoading] = useState(true)
  const [vendas, setVendas] = useState<any[]>([])
  const [itens, setItens] = useState<any[]>([])
  const [financeiro, setFinanceiro] = useState<any[]>([])
  const [produtos, setProdutos] = useState<any[]>([])
  const [ordens, setOrdens] = useState<any[]>([])

  async function load() {
    setLoading(true)
    const user_id = await getUserId()
    const inicio = dateDaysAgo(Number(periodo) - 1)
    const inicioIso = `${inicio}T00:00:00`
    const fimIso = `${today()}T23:59:59`

    const [salesRes, finRes, prodRes, ordRes] = await Promise.all([
      supabase.from('sales').select('*').eq('user_id', user_id)
        .gte('created_at', inicioIso).lte('created_at', fimIso)
        .order('created_at'),
      supabase.from('financial_entries').select('*').eq('user_id', user_id)
        .gte('created_at', inicioIso).lte('created_at', fimIso),
      supabase.from('products').select('*').eq('user_id', user_id).eq('is_active', true),
      supabase.from('service_orders').select('*').eq('user_id', user_id)
        .gte('order_date', inicio).lte('order_date', today())
    ])

    const sales = (salesRes.data || []).filter((s: any) => s.status !== 'cancelada')
    const ids = sales.map(s => s.id)
    let saleItems: any[] = []
    if (ids.length) {
      const { data } = await supabase.from('sale_items')
        .select('*, products(name, product_code)')
        .eq('user_id', user_id).in('sale_id', ids)
      saleItems = data || []
    }

    setVendas(sales)
    setItens(saleItems)
    setFinanceiro(finRes.data || [])
    setProdutos(prodRes.data || [])
    setOrdens(ordRes.data || [])
    setLoading(false)
  }

  useEffect(() => { load() }, [periodo])

  // ── Séries diárias ───────────────────────────────────────────────────────
  const dias = Number(periodo)
  const rotulosDia: string[] = []
  for (let i = dias - 1; i >= 0; i--) rotulosDia.push(dateDaysAgo(i).slice(8, 10) + '/' + dateDaysAgo(i).slice(5, 7))

  const somaPorDia = (lista: any[], campoData: string, filtro?: (x: any) => boolean) =>
    rotulosDia.map((_, idx) => {
      const dataStr = dateDaysAgo(dias - 1 - idx)
      return lista
        .filter(x => String(x[campoData] || '').slice(0, 10) === dataStr && (!filtro || filtro(x)))
        .reduce((a, x) => a + Number(x.amount ?? x.total ?? 0), 0)
    })

  const serieFaturamento = somaPorDia(vendas, 'created_at')
  const serieEntradas = somaPorDia(financeiro, 'created_at', e => ['entrada', 'suprimento', 'abertura'].includes(e.type))
  const serieSaidas = somaPorDia(financeiro, 'created_at', e => ['saida', 'sangria', 'pagar', 'cancelada'].includes(e.type))

  // ── KPIs ──────────────────────────────────────────────────────────────────
  const faturamento = vendas.reduce((a, v) => a + Number(v.total || 0), 0)
  const lucroVendas = vendas.reduce((a, v) => a + Number(v.profit || 0), 0)
  const ticket = vendas.length ? faturamento / vendas.length : 0
  const margem = faturamento > 0 ? (lucroVendas / faturamento) * 100 : 0

  const metade = Math.floor(dias / 2)
  const somaPeriodo = (lista: any[], campo: string) => lista.reduce((a, x) => a + Number(x[campo] || 0), 0)
  const fatRecente = vendas.filter(v => String(v.created_at).slice(0, 10) >= dateDaysAgo(metade - 1)).reduce((a, v) => a + Number(v.total || 0), 0)
  const fatAnterior = vendas.filter(v => {
    const d = String(v.created_at).slice(0, 10)
    return d < dateDaysAgo(metade - 1) && d >= dateDaysAgo(dias - 1)
  }).reduce((a, v) => a + Number(v.total || 0), 0)
  const deltaFat = fatAnterior > 0 ? ((fatRecente - fatAnterior) / fatAnterior) * 100 : null

  const saldoCaixa = financeiro
    .filter(e => e.paid_at && ['entrada', 'suprimento', 'abertura'].includes(e.type))
    .reduce((a, e) => a + Number(e.amount || 0), 0)
    - financeiro.filter(e => e.paid_at && ['saida', 'sangria', 'pagar', 'cancelada'].includes(e.type))
      .reduce((a, e) => a + Number(e.amount || 0), 0)

  const aReceber = financeiro.filter(e => e.type === 'receber' && !e.paid_at).reduce((a, e) => a + Math.max(0, Number(e.amount || 0) - Number(e.paid_amount || 0)), 0)
  const aPagar = financeiro.filter(e => e.type === 'pagar' && !e.paid_at).reduce((a, e) => a + Math.max(0, Number(e.amount || 0) - Number(e.paid_amount || 0)), 0)

  const ordensPendentes = ordens.filter(o => o.payment_status !== 'pago').reduce((a, o) => a + Number(o.total || 0), 0)

  // ── Estoque ───────────────────────────────────────────────────────────────
  const valorCusto = produtos.reduce((a, p) => a + Number(p.stock || 0) * Number(p.cost_price || 0), 0)
  const valorVenda = produtos.reduce((a, p) => a + Number(p.stock || 0) * Number(p.sale_price || 0), 0)
  const estoqueBaixo = produtos.filter(p => Number(p.stock || 0) <= Number(p.min_stock || 0))
  const hojeStr = today()
  const em30 = dateDaysAgo(-30)
  const vencendo = produtos.filter(p => p.validade && p.validade <= em30 && p.validade >= hojeStr)
  const vencidos = produtos.filter(p => p.validade && p.validade < hojeStr && Number(p.stock || 0) > 0)

  // ── Composições ───────────────────────────────────────────────────────────
  const porForma = (Object.values(vendas.reduce((acc: any, v) => {
    const k = v.payment_method || 'Não informado'
    acc[k] = acc[k] || { label: k, valor: 0 }
    acc[k].valor += Number(v.total || 0)
    return acc
  }, {})) as { label: string; valor: number }[]).sort((a, b) => b.valor - a.valor)

  const topProdutos = aggregateProductsSold(itens)
    .sort((a, b) => b.total - a.total).slice(0, 6)
    .map(p => ({ label: p.product, valor: p.total }))

  const vendedores = (Object.values(vendas.reduce((acc: any, v) => {
    const k = v.seller_name || v.employee_name || 'Sem vendedor'
    acc[k] = acc[k] || { label: k, valor: 0, lucro: 0, qtd: 0 }
    acc[k].valor += Number(v.total || 0)
    acc[k].lucro += Number(v.profit || 0)
    acc[k].qtd += 1
    return acc
  }, {})) as { label: string; valor: number }[]).sort((a, b) => b.valor - a.valor).slice(0, 6)

  const porCategoria = (Object.values(financeiro
    .filter(e => ['saida', 'pagar'].includes(e.type))
    .reduce((acc: any, e) => {
      const k = e.category || 'Diversos'
      acc[k] = acc[k] || { label: k, valor: 0 }
      acc[k].valor += Number(e.amount || 0)
      return acc
    }, {})) as { label: string; valor: number }[]).sort((a, b) => b.valor - a.valor)

  const clientesTop = (Object.values(vendas.reduce((acc: any, v) => {
    const k = v.customers?.name || 'Não informado'
    acc[k] = acc[k] || { label: k, valor: 0, qtd: 0 }
    acc[k].valor += Number(v.total || 0)
    acc[k].qtd += 1
    return acc
  }, {})) as { label: string; valor: number }[]).sort((a, b) => b.valor - a.valor).slice(0, 5)

  const periodoLabel = `Últimos ${periodo} dias`

  if (loading) {
    return <div className="panel text-gray-500">Carregando indicadores…</div>
  }

  return (
    <div className="space-y-4">
      {/* ── Seletor de período ── */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h3 className="text-lg font-bold">Visão geral · {periodoLabel}</h3>
          <p className="text-xs text-gray-400">Atualizado em {new Date().toLocaleString('pt-BR')}</p>
        </div>
        <div className="flex gap-2">
          {(['7', '30', '90'] as const).map(p => (
            <button
              key={p}
              className={`btn2 min-h-0 px-3 py-1.5 text-xs ${periodo === p ? 'border-yellow-500 text-amber-600' : ''}`}
              onClick={() => setPeriodo(p)}
            >
              {p} dias
            </button>
          ))}
        </div>
      </div>

      {/* ── KPIs principais ── */}
      <div className="grid gap-4 sm:grid-cols-2 xl:grid-cols-4">
        <KpiCard titulo="Faturamento" valor={money(faturamento)} delta={deltaFat} serie={serieFaturamento} cor="#eab308" icone={Banknote} detalhe={`${vendas.length} venda(s)`} />
        <KpiCard titulo="Lucro bruto" valor={money(lucroVendas)} delta={faturamento > 0 ? margem : null} serie={serieFaturamento.map((f, i) => f * (margem / 100))} cor="#374151" icone={TrendingUp} detalhe={`Margem ${margem.toFixed(1).replace('.', ',')}%`} />
        <KpiCard titulo="Ticket médio" valor={money(ticket)} cor="#f59e0b" icone={ShoppingCart} detalhe={`${vendas.length} vendas no período`} serie={serieFaturamento} />
        <KpiCard titulo="Saldo de caixa" valor={money(saldoCaixa)} cor="#6b7280" icone={Wallet} detalhe="Lançamentos pagos no período" serie={serieEntradas.map((e, i) => e - serieSaidas[i])} />
      </div>

      <div className="grid gap-4 sm:grid-cols-2 xl:grid-cols-4">
        <KpiCard titulo="A receber" valor={money(aReceber)} cor="#854d0e" icone={Receipt} detalhe="Fiados em aberto" />
        <KpiCard titulo="A pagar" valor={money(aPagar)} cor="#dc2626" icone={CalendarCheck} detalhe="Contas em aberto" />
        <KpiCard titulo="Ordens de serviço" valor={money(ordensPendentes)} cor="#9ca3af" icone={ClipboardList} detalhe={`${ordens.length} ordens no período`} />
        <KpiCard titulo="Valor em estoque" valor={money(valorVenda)} cor="#facc15" icone={Package} detalhe={`Custo: ${money(valorCusto)} · ${produtos.length} itens`} />
      </div>

      {/* ── Gráfico principal: faturamento ── */}
      <section className="panel">
        <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
          <h3>Faturamento diário</h3>
          <Legenda series={[{ nome: 'Faturamento', cor: '#eab308' }]} />
        </div>
        <LineChart labels={rotulosDia} series={[{ nome: 'Faturamento', valores: serieFaturamento, cor: '#eab308' }]} />
      </section>

      {/* ── Fluxo de caixa ── */}
      <section className="panel">
        <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
          <h3>Fluxo de caixa (entradas × saídas)</h3>
          <Legenda series={[{ nome: 'Entradas', cor: '#eab308' }, { nome: 'Saídas', cor: '#374151' }]} />
        </div>
        <BarChart labels={rotulosDia} entradas={serieEntradas} saidas={serieSaidas} />
      </section>

      {/* ── Composição ── */}
      <div className="grid gap-4 xl:grid-cols-2">
        <section className="panel">
          <h3>Vendas por forma de pagamento</h3>
          <DonutChart dados={porForma} />
        </section>
        <section className="panel">
          <h3>Despesas por categoria</h3>
          <DonutChart dados={porCategoria} />
        </section>
      </div>

      {/* ── Rankings ── */}
      <div className="grid gap-4 xl:grid-cols-3">
        <section className="panel">
          <h3>Top produtos (faturamento)</h3>
          <HBarChart dados={topProdutos} />
        </section>
        <section className="panel">
          <h3>Vendedores</h3>
          <HBarChart dados={vendedores} />
        </section>
        <section className="panel">
          <h3>Top clientes</h3>
          <HBarChart dados={clientesTop} />
        </section>
      </div>

      {/* ── Alertas de operação ── */}
      <div className="grid gap-4 xl:grid-cols-3">
        <section className={`panel ${estoqueBaixo.length ? 'border-yellow-500/40' : ''}`}>
          <h3>Estoque baixo ({estoqueBaixo.length})</h3>
          {estoqueBaixo.length ? (
            <ul className="space-y-2 text-sm">
              {estoqueBaixo.slice(0, 6).map(p => (
                <li key={p.id} className="flex justify-between gap-2">
                  <span className="truncate">{p.name}</span>
                  <b className={Number(p.stock || 0) === 0 ? 'text-red-600' : 'text-amber-600'}>{p.stock} un</b>
                </li>
              ))}
            </ul>
          ) : <p className="text-sm text-gray-400">Nenhum item abaixo do mínimo. ✅</p>}
        </section>

        <section className={`panel ${vencidos.length ? 'border-red-300' : ''}`}>
          <h3>Produtos vencidos ({vencidos.length})</h3>
          {vencidos.length ? (
            <ul className="space-y-2 text-sm">
              {vencidos.slice(0, 6).map(p => (
                <li key={p.id} className="flex justify-between gap-2">
                  <span className="truncate">{p.name}</span>
                  <b className="text-red-600">{brDate(p.validade)}</b>
                </li>
              ))}
            </ul>
          ) : <p className="text-sm text-gray-400">Nenhum produto vencido. ✅</p>}
        </section>

        <section className={`panel ${vencendo.length ? 'border-yellow-500/40' : ''}`}>
          <h3>Vencem em 30 dias ({vencendo.length})</h3>
          {vencendo.length ? (
            <ul className="space-y-2 text-sm">
              {vencendo.slice(0, 6).map(p => (
                <li key={p.id} className="flex justify-between gap-2">
                  <span className="truncate">{p.name}</span>
                  <b className="text-amber-600">{brDate(p.validade)}</b>
                </li>
              ))}
            </ul>
          ) : <p className="text-sm text-gray-400">Nada vencendo nos próximos 30 dias. ✅</p>}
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

  // Dinheiro que deveria estar na gaveta (não inclui Pix/cartão)
  const ehDinheiro = (m: string) => (m || '').toLowerCase() === 'dinheiro'
  const somaDinheiro = (desdeISO: string | null, tipos: string[]) =>
    entries
      .filter(e => (!desdeISO || String(e.created_at) >= desdeISO) && ehDinheiro(e.payment_method) && tipos.includes(e.type))
      .reduce((a, e) => a + Number(e.amount || 0), 0)
  // Com sessão aberta: valor inicial + entradas/saídas EM DINHEIRO desde a abertura.
  // Sem sessão: saldo de dinheiro do mês filtrado.
  // (abertura/fechamento ficam de fora: o valor inicial já vem da sessão)
  const dinheiroEmCaixa = session
    ? Number(session.opening_amount || 0)
      + somaDinheiro(session.opened_at, ['entrada', 'suprimento'])
      - somaDinheiro(session.opened_at, ['saida', 'sangria'])
    : somaDinheiro(null, ['entrada', 'suprimento']) - somaDinheiro(null, ['saida', 'sangria'])

  // Diferença do fechamento: contado NA GAVETA x esperado EM DINHEIRO
  const difference = closingAmount === '' ? 0 : Number(closingAmount || 0) - dinheiroEmCaixa
  const FORMAS_ORDEM = ['Dinheiro', 'Pix', 'Cartão de crédito', 'Cartão de débito', 'Fiado']
  const recebimentos = entries.filter(e => e.type === 'entrada')
  const porForma = (Object.values(recebimentos.reduce((acc: Record<string, { nome: string; total: number }>, e) => {
    const nome = e.payment_method || 'Outros'
    if (!acc[nome]) acc[nome] = { nome, total: 0 }
    acc[nome].total += Number(e.amount || 0)
    return acc
  }, {})) as { nome: string; total: number }[]).sort((a, b) => {
    const ia = FORMAS_ORDEM.indexOf(a.nome)
    const ib = FORMAS_ORDEM.indexOf(b.nome)
    return (ia === -1 ? 99 : ia) - (ib === -1 ? 99 : ib) || b.total - a.total
  })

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
      category: 'Movimentação de caixa',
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
    const diff = value - dinheiroEmCaixa

    await supabase
      .from('cash_sessions')
      .update({
        closed_at: new Date().toISOString(),
        closing_amount: value,
        expected_amount: dinheiroEmCaixa,
        difference: diff,
        status: 'fechado'
      })
      .eq('id', session.id)
      .eq('user_id', user_id)

    await supabase.from('financial_entries').insert({
      user_id,
      description: 'Fechamento de caixa',
      type: 'fechamento',
      category: 'Movimentação de caixa',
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
      category: 'Movimentação de caixa',
      payment_method: 'Dinheiro',
      amount: value,
      paid_at: new Date().toISOString(),
      cash_session_id: session.id
    })

    setMessage(type === 'sangria' ? 'Sangria registrada.' : 'Suprimento registrado.')
    await load()
  }

  async function quickDespesa() {
    const value = Number(prompt('Valor da despesa/compra (ex: 45.90):') || 0)
    if (!value) return

    const description = (prompt('Descrição (ex: compra de capinhas no centro):') || '').trim()

    const categoria = (prompt(
      'Categoria (Custo de mercadoria, Transporte/Frete, Embalagens, Manutenção, Marketing, Aluguel, Energia, Água, Internet/Telefone, Diversos):',
      'Custo de mercadoria'
    ) || 'Custo de mercadoria').trim()

    const forma = (prompt('Forma de pagamento (Dinheiro, Pix, Cartão de débito, Cartão de crédito):', 'Pix') || 'Pix').trim()

    const user_id = await getUserId()

    await supabase.from('financial_entries').insert({
      user_id,
      description: description || 'Despesa avulsa',
      type: 'saida',
      category: categoria || 'Custo de mercadoria',
      payment_method: forma,
      amount: value,
      paid_at: new Date().toISOString(),
      cash_session_id: session?.id || null
    })

    setMessage(
      `Despesa de ${money(value)} registrada (${forma}). ` +
      (forma.toLowerCase() === 'dinheiro'
        ? 'Como foi paga em dinheiro, o valor sai da gaveta.'
        : 'Como não foi paga em dinheiro, não afeta o dinheiro em caixa.')
    )
    await load()
  }

  return (
    <div className="space-y-4">
      <div className="grid md:grid-cols-5 gap-4">
        <Card title="Status" value={session ? 'Aberto' : 'Fechado'} icon={Banknote} />
        <Card title="Valor inicial" value={money(Number(session?.opening_amount || 0))} icon={Banknote} />
        <Card title="Entradas" value={money(entradas)} icon={Receipt} />
        <Card title="Saídas" value={money(saidas)} icon={CalendarCheck} />
        <Card title="Esperado em dinheiro" value={money(dinheiroEmCaixa)} icon={BarChart3} />
      </div>

      <section className="panel">
        <h3>Recebimentos por forma de pagamento</h3>
        <div className="grid grid-cols-2 gap-3 sm:grid-cols-3 lg:grid-cols-6">
          {porForma.map(f => (
            <div key={f.nome} className="mini">
              <p className="text-xs text-gray-500">{f.nome}</p>
              <b>{money(f.total)}</b>
            </div>
          ))}
          {!porForma.length && <p className="text-sm text-gray-400">Sem recebimentos no período.</p>}
        </div>
        <p className="mt-3 text-xs text-gray-500">
          Dinheiro em caixa (esperado): <b className="text-amber-600">{money(dinheiroEmCaixa)}</b> — valor inicial/troco + entradas em dinheiro − sangrias e saídas em dinheiro (não inclui Pix e cartão, que ficam no extrato).
        </p>
      </section>

      {homeShopAccount ? (
        <section className="panel">
          <h3>Caixa permanente</h3>
          <p className="mini mt-2">O caixa da HOMEshop permanece aberto automaticamente. Não é necessário abrir ou fechar o caixa.</p>
          <div className="grid md:grid-cols-3 gap-3 mt-4">
            <button className="btn2" onClick={() => quickEntry('sangria')}>Sangria</button>
            <button className="btn2" onClick={() => quickEntry('suprimento')}>Suprimento</button>
            <button className="btn2" onClick={quickDespesa}>Despesa / compra</button>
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
            <div className="grid md:grid-cols-6 gap-3">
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
                <b className={difference < 0 ? 'text-red-500' : 'text-amber-600'}>
                  {money(difference)}
                </b>
                <p className="mt-1 text-xs text-gray-500">Esperado em dinheiro: {money(dinheiroEmCaixa)}</p>
              </div>

              <button className="btn self-end" onClick={closeCash}>Fechar caixa</button>
              <button className="btn2 self-end" onClick={() => quickEntry('sangria')}>Sangria</button>
              <button className="btn2 self-end" onClick={() => quickEntry('suprimento')}>Suprimento</button>
              <button className="btn2 self-end" onClick={quickDespesa}>Despesa / compra</button>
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
                    <span className="text-gray-400">-</span>
                  )}
                </td>
              </tr>
            ))}
            {!entries.length && <tr><td colSpan={5} className="text-gray-400">Nenhum lançamento no período.</td></tr>}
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
  const [filtroCategoria, setFiltroCategoria] = useState('')
  const [filtroTipo, setFiltroTipo] = useState('')
  const [form, setForm] = useState<any>({
    description: '',
    type: 'entrada',
    payment_method: 'Dinheiro',
    amount: '',
    due_date: '',
    paid_at: '',
    category: 'Receita de vendas',
    fee: '',
    notes: ''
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

  const monthEntries = entries.filter(e => {
    const dataRef = String(e.paid_at || e.created_at || '').slice(0, 7)
    if (dataRef !== month) return false
    if (filtroTipo && e.type !== filtroTipo) return false
    if (filtroCategoria && (e.category || 'Diversos') !== filtroCategoria) return false
    return true
  })

  const entradaTypes = ['entrada', 'suprimento', 'abertura']
  const saidaTypes = ['saida', 'sangria', 'pagar', 'cancelada']

  // Quanto ainda falta receber/pagar de cada lançamento (suporta pagamento parcial)
  const restanteDe = (e: any) => Math.max(0, Number(e.amount || 0) - Number(e.paid_amount || 0))

  const saldoAtual =
    entries.filter(e => e.paid_at && entradaTypes.includes(e.type)).reduce((a, e) => a + Number(e.amount || 0) - Number(e.fee || 0), 0)
    - entries.filter(e => e.paid_at && saidaTypes.includes(e.type)).reduce((a, e) => a + Number(e.amount || 0), 0)

  const aReceber = entries.filter(e => e.type === 'receber' && !e.paid_at).reduce((a, e) => a + restanteDe(e), 0)
  const aPagar = entries.filter(e => e.type === 'pagar' && !e.paid_at).reduce((a, e) => a + restanteDe(e), 0)
  const saldoPrevisto = saldoAtual + aReceber - aPagar

  // Aging: contas vencidas e a vencer nos próximos 7 dias (com saldo em aberto)
  const hojeStr = today()
  const vencidas = entries.filter(e => !e.paid_at && e.due_date && e.due_date < hojeStr && ['receber', 'pagar'].includes(e.type) && restanteDe(e) > 0.004)
    .sort((a, b) => String(a.due_date).localeCompare(String(b.due_date)))
  const vencendo = entries.filter(e => !e.paid_at && e.due_date && e.due_date >= hojeStr && e.due_date <= dateDaysAgo(-7) && ['receber', 'pagar'].includes(e.type) && restanteDe(e) > 0.004)

  // Fiado agrupado por cliente (só contas com saldo em aberto)
  const fiadoClientes = (Object.values(entries
    .filter(e => e.type === 'receber' && !e.paid_at && restanteDe(e) > 0.004)
    .reduce((acc: Record<string, { nome: string; customer_id: string | null; total: number; qtd: number }>, e) => {
      const key = e.customer_id || 'sem-cliente'
      if (!acc[key]) acc[key] = { nome: e.customers?.name || 'Sem cliente vinculado', customer_id: e.customer_id || null, total: 0, qtd: 0 }
      acc[key].total += restanteDe(e)
      acc[key].qtd += 1
      return acc
    }, {})) as { nome: string; customer_id: string | null; total: number; qtd: number }[])
    .sort((a, b) => b.total - a.total)

  // DRE simplificado do mês (regime: pago no mês)
  const entradasMes = entries.filter(e => e.paid_at && String(e.paid_at).slice(0, 7) === month && entradaTypes.includes(e.type))
  const saidasMes = entries.filter(e => e.paid_at && String(e.paid_at).slice(0, 7) === month && saidaTypes.includes(e.type))
  const receitaVendas = entradasMes.filter(e => e.category === 'Receita de vendas').reduce((a, e) => a + Number(e.amount || 0) - Number(e.fee || 0), 0)
  const receitaServicos = entradasMes.filter(e => e.category === 'Receita de serviços').reduce((a, e) => a + Number(e.amount || 0) - Number(e.fee || 0), 0)
  const receitaOutras = entradasMes.filter(e => !['Receita de vendas', 'Receita de serviços', 'Movimentação de caixa'].includes(e.category || '')).reduce((a, e) => a + Number(e.amount || 0), 0)
  const despesasMes = saidasMes.filter(e => e.category !== 'Movimentação de caixa').reduce((a, e) => a + Number(e.amount || 0), 0)
  const taxasCartao = entradasMes.reduce((a, e) => a + Number(e.fee || 0), 0)
  const receitaTotal = receitaVendas + receitaServicos + receitaOutras
  const resultadoMes = receitaTotal - despesasMes

  const days = Array.from({ length: new Date(Number(month.slice(0,4)), Number(month.slice(5,7)), 0).getDate() }, (_, i) => {
    const day = String(i + 1).padStart(2, '0')
    const date = `${month}-${day}`
    const entradas = entries.filter(e => String(e.paid_at || e.created_at).slice(0, 10) === date && entradaTypes.includes(e.type)).reduce((a, e) => a + Number(e.amount || 0), 0)
    const saidas = entries.filter(e => String(e.paid_at || e.created_at).slice(0, 10) === date && saidaTypes.includes(e.type)).reduce((a, e) => a + Number(e.amount || 0), 0)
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
      paid_at: form.paid_at ? new Date(form.paid_at).toISOString() : null,
      category: form.category || 'Diversos',
      fee: Number(form.fee || 0),
      notes: form.notes || ''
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
    setForm({ description: '', type: 'entrada', payment_method: 'Dinheiro', amount: '', due_date: '', paid_at: '', category: 'Receita de vendas', fee: '', notes: '' })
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
      paid_at: entry.paid_at ? String(entry.paid_at).slice(0, 10) : '',
      category: entry.category || 'Diversos',
      fee: String(entry.fee || ''),
      notes: entry.notes || ''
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

  async function baixaFinanceira(entry: any) {
    const restante = restanteDe(entry)
    const entrada = entry.type === 'receber'
    const valorStr = prompt(
      `${entrada ? 'Valor recebido do cliente' : 'Valor pago'} — restante: ${money(restante)}\n(Valor cheio quita a conta; menor registra pagamento parcial.)`,
      restante.toFixed(2)
    )
    if (valorStr === null) return
    const valor = Number(valorStr.replace(',', '.'))
    if (!valor || valor <= 0) return setMessage('Valor inválido.')
    const forma = (prompt('Forma de pagamento (Dinheiro, Pix, Cartão de débito, Cartão de crédito):', 'Dinheiro') || 'Dinheiro').trim()
    const user_id = await getUserId()
    const novoPago = Number(entry.paid_amount || 0) + valor
    const quitado = valor >= restante - 0.005

    const { error } = await supabase
      .from('financial_entries')
      .update({
        paid_amount: quitado ? Number(entry.amount || 0) : novoPago,
        ...(quitado ? { paid_at: new Date().toISOString() } : {})
      })
      .eq('id', entry.id)
      .eq('user_id', user_id)
    if (error) return setMessage(error.message)

    // Dinheiro que entrou do fiado: registra como entrada para cair no saldo e no DRE
    if (entrada) {
      await supabase.from('financial_entries').insert({
        user_id,
        customer_id: entry.customer_id || null,
        sale_id: entry.sale_id || null,
        service_order_id: entry.service_order_id || null,
        romaneio_id: entry.romaneio_id || null,
        description: `${quitado ? 'Recebimento' : 'Recebimento parcial'} — ${entry.description}`,
        type: 'entrada',
        category: entry.category || 'Receita de vendas',
        payment_method: forma,
        amount: valor,
        paid_at: new Date().toISOString()
      })
    }

    setMessage(
      quitado
        ? `Conta quitada (${money(valor)} em ${forma}).`
        : `${entrada ? 'Recebimento' : 'Pagamento'} parcial de ${money(valor)} registrado. Restante: ${money(Math.max(0, restante - valor))}.`
    )
    await load()
  }

  // Recebe do cliente distribuindo pelas contas mais antigas primeiro
  async function receberCliente(c: { nome: string; customer_id: string | null }) {
    const contas = entries
      .filter(e => e.type === 'receber' && !e.paid_at && restanteDe(e) > 0.004 && (e.customer_id || 'sem-cliente') === (c.customer_id || 'sem-cliente'))
      .sort((a, b) => String(a.due_date || a.created_at).localeCompare(String(b.due_date || b.created_at)))
    if (!contas.length) return

    const total = contas.reduce((a, e) => a + restanteDe(e), 0)
    const valorStr = prompt(
      `${c.nome} tem ${contas.length} conta(s) em aberto — total ${money(total)}.\nQuanto o cliente pagou agora? (Valor cheio quita tudo.)`,
      total.toFixed(2)
    )
    if (valorStr === null) return
    const valor = Number(valorStr.replace(',', '.'))
    if (!valor || valor <= 0) return setMessage('Valor inválido.')
    const forma = (prompt('Forma de pagamento (Dinheiro, Pix, Cartão de débito, Cartão de crédito):', 'Dinheiro') || 'Dinheiro').trim()
    const user_id = await getUserId()

    let falta = valor
    const detalhes: string[] = []
    for (const conta of contas) {
      if (falta <= 0.004) break
      const quita = falta >= restanteDe(conta) - 0.005
      const pagoAgora = quita ? restanteDe(conta) : falta
      const novoPago = Number(conta.paid_amount || 0) + pagoAgora

      const { error } = await supabase
        .from('financial_entries')
        .update({
          paid_amount: quita ? Number(conta.amount || 0) : novoPago,
          ...(quita ? { paid_at: new Date().toISOString() } : {})
        })
        .eq('id', conta.id)
        .eq('user_id', user_id)
      if (error) return setMessage(error.message)

      detalhes.push(`${conta.description}: ${quita ? 'quitada' : `parcial ${money(pagoAgora)}`}`)
      falta -= pagoAgora
    }

    // Dinheiro que entrou do fiado (uma só entrada pelo total)
    await supabase.from('financial_entries').insert({
      user_id,
      customer_id: c.customer_id || null,
      description: `Recebimento de fiado — ${c.nome}`,
      type: 'entrada',
      category: contas[0].category || 'Receita de vendas',
      payment_method: forma,
      amount: valor,
      paid_at: new Date().toISOString()
    })

    setMessage(
      `Recebido ${money(valor)} de ${c.nome} (${forma}). ${detalhes.join(' · ')}` +
      (falta > 0.004 ? ` · Pagou ${money(valor - falta)} a mais que o restante — confira se era crédito para o cliente.` : '')
    )
    await load()
  }

  function cancelEdit() {
    setEditingId(null)
    setForm({ description: '', type: 'entrada', payment_method: 'Dinheiro', amount: '', due_date: '', paid_at: '', category: 'Receita de vendas', fee: '', notes: '' })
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

      {/* ── DRE simplificado do mês ── */}
      <section className="panel">
        <h3>Resultado do mês (DRE simplificado) · {month}</h3>
        <div className="grid gap-3 sm:grid-cols-2 xl:grid-cols-4">
          <div className="mini"><p className="text-xs text-gray-500">Receita de vendas</p><b className="text-amber-600">{money(receitaVendas)}</b></div>
          <div className="mini"><p className="text-xs text-gray-500">Receita de serviços</p><b className="text-amber-600">{money(receitaServicos)}</b></div>
          <div className="mini"><p className="text-xs text-gray-500">Outras receitas</p><b className="text-amber-600">{money(receitaOutras)}</b></div>
          <div className="mini"><p className="text-xs text-gray-500">Taxas de cartão</p><b className="text-amber-600">-{money(taxasCartao)}</b></div>
          <div className="mini"><p className="text-xs text-gray-500">Despesas do mês</p><b className="text-red-500">{money(despesasMes)}</b></div>
          <div className="mini"><p className="text-xs text-gray-500">Receita total</p><b>{money(receitaTotal)}</b></div>
          <div className="mini col-span-full sm:col-span-2 xl:col-span-2 border-yellow-500/40">
            <p className="text-xs text-gray-500">Resultado líquido</p>
            <b className={`text-lg ${resultadoMes >= 0 ? 'text-amber-600' : 'text-red-600'}`}>{money(resultadoMes)}</b>
          </div>
        </div>
      </section>

      {/* ── Aging de contas ── */}
      {(vencidas.length > 0 || vencendo.length > 0) && (
        <section className="panel border-red-300">
          <h3>Contas vencidas e a vencer (7 dias)</h3>
          <div className="grid gap-4 xl:grid-cols-2">
            <div>
              <p className="mb-2 text-xs font-bold uppercase text-red-500">Vencidas ({vencidas.length})</p>
              <ul className="space-y-1.5 text-sm">
                {vencidas.slice(0, 8).map(e => (
                  <li key={e.id} className="flex items-center justify-between gap-2">
                    <span className="truncate">{e.description} <span className="text-gray-400">· {e.type === 'receber' ? 'a receber' : 'a pagar'}</span></span>
                    <span className="shrink-0"><b className="text-red-600">{money(restanteDe(e))}</b> <span className="text-xs text-gray-400">{brDate(e.due_date)}</span></span>
                  </li>
                ))}
                {vencidas.length > 8 && <li className="text-xs text-gray-400">+ {vencidas.length - 8} outras…</li>}
              </ul>
            </div>
            <div>
              <p className="mb-2 text-xs font-bold uppercase text-amber-600">Vencem em 7 dias ({vencendo.length})</p>
              <ul className="space-y-1.5 text-sm">
                {vencendo.slice(0, 8).map(e => (
                  <li key={e.id} className="flex items-center justify-between gap-2">
                    <span className="truncate">{e.description}</span>
                    <span className="shrink-0"><b>{money(restanteDe(e))}</b> <span className="text-xs text-gray-400">{brDate(e.due_date)}</span></span>
                  </li>
                ))}
                {!vencendo.length && <li className="text-xs text-gray-400">Nenhuma conta a vencer.</li>}
              </ul>
            </div>
          </div>
        </section>
      )}

      {/* ── Fiado por cliente ── */}
      <section className="panel">
        <h3>Fiado por cliente (a receber)</h3>
        {fiadoClientes.length ? (
          <div className="grid gap-3 sm:grid-cols-2 lg:grid-cols-3">
            {fiadoClientes.map(c => (
              <div key={c.customer_id || c.nome} className="mini flex items-center justify-between gap-3">
                <div className="min-w-0">
                  <p className="truncate font-bold text-gray-900">{c.nome}</p>
                  <p className="text-xs text-gray-500">{c.qtd} conta(s) em aberto</p>
                  <b className="text-amber-600">{money(c.total)}</b>
                </div>
                <button type="button" className="btn" onClick={() => receberCliente(c)}>Receber</button>
              </div>
            ))}
          </div>
        ) : (
          <p className="text-sm text-gray-400">Nenhum fiado em aberto — tudo recebido!</p>
        )}
      </section>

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
            <label className="label">Categoria (DRE)</label>
            <select className="input" value={form.category} onChange={e => setForm({ ...form, category: e.target.value })}>
              {CATEGORIAS_FINANCEIRO.map(c => <option key={c}>{c}</option>)}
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
            <label className="label">Taxa cartão (R$)</label>
            <input className="input" type="number" step="0.01" placeholder="0.00" value={form.fee} onChange={e => setForm({ ...form, fee: e.target.value })} />
          </div>

          <div>
            <label className="label">Vencimento</label>
            <input className="input" type="date" value={form.due_date} onChange={e => setForm({ ...form, due_date: e.target.value })} />
          </div>

          <div>
            <label className="label">Data de pagamento</label>
            <input className="input" type="date" value={form.paid_at} onChange={e => setForm({ ...form, paid_at: e.target.value })} />
          </div>

          <div className="md:col-span-2">
            <label className="label">Observações / nº do documento</label>
            <input className="input" placeholder="Ex: NF-e 12345, recibo…" value={form.notes} onChange={e => setForm({ ...form, notes: e.target.value })} />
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
              <div className="col-span-1 text-gray-500">{d.day}</div>
              <div className="col-span-5 bg-gray-200 rounded-md h-4">
                <div className="bar-in h-4" style={{ width: `${(d.entradas / maxBar) * 100}%` }} />
              </div>
              <div className="col-span-2 text-amber-600">{money(d.entradas)}</div>
              <div className="col-span-3 bg-gray-200 rounded-md h-4">
                <div className="bar-out h-4" style={{ width: `${(d.saidas / maxBar) * 100}%` }} />
              </div>
              <div className="col-span-1 text-red-500">{money(d.saidas)}</div>
            </div>
          ))}
        </div>
      </section>

      <section className="panel">
        <h3>Consultar lançamentos financeiros</h3>
        <div className="mb-4 grid gap-3 sm:grid-cols-3">
          <div>
            <label className="label">Filtrar por categoria</label>
            <select className="input" value={filtroCategoria} onChange={e => setFiltroCategoria(e.target.value)}>
              <option value="">Todas</option>
              {CATEGORIAS_FINANCEIRO.map(c => <option key={c}>{c}</option>)}
            </select>
          </div>
          <div>
            <label className="label">Filtrar por tipo</label>
            <select className="input" value={filtroTipo} onChange={e => setFiltroTipo(e.target.value)}>
              <option value="">Todos</option>
              <option value="entrada">Entrada</option>
              <option value="saida">Saída</option>
              <option value="receber">A receber</option>
              <option value="pagar">A pagar</option>
              <option value="sangria">Sangria</option>
              <option value="suprimento">Suprimento</option>
            </select>
          </div>
          <div className="flex items-end">
            <button className="btn2 w-full" onClick={() => exportCsvFinanceiro(monthEntries)}>
              <Download size={16} className="mr-1 inline" /> Exportar CSV (contábil)
            </button>
          </div>
        </div>
        <div className="overflow-auto">
          <table className="w-full text-sm">
            <thead>
              <tr>
                <th>Data</th>
                <th>Descrição</th>
                <th>Tipo</th>
                <th>Categoria</th>
                <th>Forma</th>
                <th>Cliente/Fornecedor</th>
                <th>Valor</th>
                <th>Taxa</th>
                <th>Status</th>
                <th>Ações</th>
              </tr>
            </thead>
            <tbody>
              {monthEntries.map(e => (
                <tr key={e.id}>
                  <td>{new Date(e.paid_at || e.created_at).toLocaleDateString('pt-BR')}</td>
                  <td>{e.description}{e.notes ? <span className="block text-xs text-gray-400">{e.notes}</span> : null}</td>
                  <td>{e.type}</td>
                  <td><span className="tag-green" style={{ background: 'rgba(234,179,8,.15)', color: '#a16207' }}>{e.category || 'Diversos'}</span></td>
                  <td>{e.payment_method || '-'}</td>
                  <td>{e.customers?.name || e.suppliers?.name || '-'}</td>
                  <td>{money(e.amount)}{Number(e.paid_amount || 0) > 0 && !e.paid_at ? <span className="block text-xs text-gray-400">Resta {money(restanteDe(e))}</span> : null}</td>
                  <td>{Number(e.fee || 0) > 0 ? <span className="text-amber-600">{money(e.fee)}</span> : '-'}</td>
                  <td>{e.paid_at
                    ? <span className="tag-green">Pago</span>
                    : Number(e.paid_amount || 0) > 0
                      ? <span className="tag-yellow">Parcial</span>
                      : <span className="tag-yellow">Aberto</span>}</td>
                  <td className="space-x-2 whitespace-nowrap">
                    {!e.paid_at && <button className="btn2" onClick={() => baixaFinanceira(e)}>{e.type === 'receber' ? 'Receber' : e.type === 'pagar' ? 'Pagar' : 'Baixar'}</button>}
                    <button className="btn2" onClick={() => edit(e)}>Alterar</button>
                    <button className="btn-danger" onClick={() => remove(e)}>Excluir</button>
                  </td>
                </tr>
              ))}
              {!monthEntries.length && <tr><td colSpan={10} className="text-gray-400">Nenhum lançamento no mês.</td></tr>}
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
      category: 'Receita de vendas',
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
      {!cashSession && !homeShopAccount && <div className="panel border-yellow-500/40"><h3>Caixa fechado</h3><p className="text-amber-600">Abra o caixa antes de usar o PDV.</p></div>}
    <div className="grid xl:grid-cols-3 gap-4">
      <section className="panel">
        <h3>Buscar produto</h3>
        <div className="relative">
          <Search className="absolute left-3 top-3.5 text-gray-400" size={18}/>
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
          {filtered.map(p => <button key={p.id} onClick={() => addProduct(p)} className="mini w-full text-left hover:border-yellow-500"><div className="flex justify-between gap-3"><div><b>{p.name}</b><p className="text-xs text-gray-400">Cód: {p.product_code || '-'} • Qtd: {p.stock}</p></div><b>{money(p.sale_price)}</b></div></button>)}
          {!filtered.length && query.trim() && (
            <div className="mini space-y-3 text-center">
              <p className="text-sm text-gray-500">Nenhum produto encontrado para <b>"{query.trim()}"</b>.</p>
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
          <div className="mini">Total<br/><b className="text-2xl text-amber-600">{money(total)}</b></div>
        </div>

        {isCash && cart.length > 0 && (
          <div className="mt-5 rounded-xl border border-yellow-500/30 bg-yellow-500/10 p-4 space-y-3">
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
              <div className={`mini ${troco < 0 ? 'border-red-300' : 'border-yellow-500/40'}`}>
                {troco < 0 ? (
                  <>Falta<br/><b className="text-2xl text-red-500">{money(-troco)}</b></>
                ) : (
                  <>Troco<br/><b className="text-2xl text-amber-600">{money(troco)}</b></>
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
              <p className="text-xs text-gray-500">Cadastro rápido sem sair do PDV.</p>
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

          {quickMessage && <p className="mt-3 mini border-red-300 text-red-500">{quickMessage}</p>}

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

  // Ajuste de inventário: define a quantidade real contada e registra movimentação
  async function ajustarInventario(item: Product) {
    if (!item.id) return
    const atual = Number(item.stock || 0)
    const entrada = prompt(
      `Ajuste de inventário — ${item.name}\n\nEstoque atual: ${atual}\nDigite a quantidade CONTADA (estoque real):`,
      String(atual)
    )
    if (entrada === null) return
    const novo = Number(entrada.replace(',', '.'))
    if (!Number.isFinite(novo) || novo < 0) return alert('Quantidade inválida.')
    if (novo === atual) return setMessage('Sem alteração: quantidade contada igual ao estoque atual.')

    const motivo = prompt('Motivo do ajuste (opcional):', 'Contagem de inventário') || 'Contagem de inventário'
    const user_id = await getUserId()
    const delta = novo - atual

    const { error } = await supabase.from('products')
      .update({ stock: novo })
      .eq('id', item.id)
      .eq('user_id', user_id)
    if (error) return setMessage(error.message)

    await supabase.from('stock_movements').insert({
      user_id,
      product_id: item.id,
      movement_type: 'ajuste_inventario',
      quantity: delta,
      previous_stock: atual,
      new_stock: novo,
      reason: motivo
    })

    setMessage(`Estoque de "${item.name}" ajustado: ${atual} → ${novo} (${delta > 0 ? '+' : ''}${delta}).`)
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

          <div>
            <label className="label">Validade</label>
            <input className="input" type="date" value={form.validade || ''} onChange={e => setForm({ ...form, validade: e.target.value })} />
          </div>

          <div>
            <label className="label">NCM (fiscal)</label>
            <input className="input" placeholder="Ex: 85171231" value={form.ncm || ''} onChange={e => setForm({ ...form, ncm: e.target.value })} />
          </div>

          <div className="md:col-span-2">
            <label className="label">Margem calculada</label>
            <div className="input flex items-center justify-between bg-gray-50">
              {(() => {
                const custo = Number(form.cost_price || 0)
                const venda = Number(form.sale_price || 0)
                const lucro = venda - custo
                const pct = venda > 0 ? (lucro / venda) * 100 : 0
                return (
                  <>
                    <span className="text-gray-500 text-xs">Lucro por unidade: <b className={lucro >= 0 ? 'text-amber-600' : 'text-red-600'}>{money(lucro)}</b></span>
                    <b className={pct >= 30 ? 'text-amber-600' : pct >= 15 ? 'text-amber-600' : 'text-red-600'}>{pct.toFixed(1).replace('.', ',')}%</b>
                  </>
                )
              })()}
            </div>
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
                <th>Margem</th>
                <th>Validade</th>
                <th>Marca</th>
                <th>Status</th>
                <th>Ações</th>
              </tr>
            </thead>
            <tbody>
              {filteredItems.map(p => {
                const lucro = Number(p.sale_price || 0) - Number(p.cost_price || 0)
                const pct = Number(p.sale_price || 0) > 0 ? (lucro / Number(p.sale_price)) * 100 : 0
                const hojeStr = today()
                const vencido = p.validade && p.validade < hojeStr
                const venceSoon = p.validade && !vencido && p.validade <= dateDaysAgo(-30)
                return (
                <tr key={p.id}>
                  <td>{p.name}</td>
                  <td>{p.product_code || '-'}</td>
                  <td>{p.barcode || '-'}</td>
                  <td className={Number(p.stock || 0) <= Number(p.min_stock || 0) ? 'font-bold text-amber-600' : ''}>{p.stock}</td>
                  <td>{money(p.cost_price)}</td>
                  <td>{money(p.sale_price)}</td>
                  <td><b className={pct >= 30 ? 'text-amber-600' : pct >= 15 ? 'text-amber-600' : 'text-red-600'}>{pct.toFixed(0)}%</b></td>
                  <td>
                    {p.validade
                      ? <span className={vencido ? 'tag-red' : venceSoon ? 'tag-yellow' : 'tag-green'}>{brDate(p.validade)}</span>
                      : '-'}
                  </td>
                  <td>{p.brand || '-'}</td>
                  <td>{p.is_active === false ? 'Inativo' : 'Ativo'}</td>
                  <td className="space-x-2 whitespace-nowrap">
                    <button className="btn2" onClick={() => ajustarInventario(p)}>Ajustar</button>
                    <button className="btn2" onClick={() => edit(p)}>Alterar</button>
                    <button className={p.is_active === false ? "btn2" : "btn-danger"} onClick={() => setProductActive(p)}>{p.is_active === false ? 'Reativar' : 'Inativar'}</button>
                  </td>
                </tr>
                )
              })}
              {!filteredItems.length && <tr><td colSpan={11} className="text-gray-400">{items.length ? 'Nenhum produto ativo corresponde à pesquisa.' : 'Nenhum produto cadastrado.'}</td></tr>}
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
            <label className="label">Nome da empresa</label>
            <input className="input" placeholder="Empresa (usado no Portal do Terceiro)" value={form.company || ''} onChange={e => setForm({ ...form, company: e.target.value })} />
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
            <label className="label">E-mail</label>
            <input className="input" placeholder="email@exemplo.com" value={form.email || ''} onChange={e => setForm({ ...form, email: e.target.value })} />
          </div>

          <div>
            <label className="label">Endereço</label>
            <input className="input" placeholder="Endereço" value={form.address || ''} onChange={e => setForm({ ...form, address: e.target.value })} />
          </div>

          <div className="md:col-span-3">
            <label className="label">Observações</label>
            <input className="input" placeholder="Observações" value={form.notes || ''} onChange={e => setForm({ ...form, notes: e.target.value })} />
          </div>
        </div>

        <p className="mt-3 text-xs text-gray-500">Dica: o <b>Portal do Terceiro</b> usa <b>Nome da empresa</b> + <b>Telefone</b> para login.</p>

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
                <th>Empresa</th>
                <th>CPF/CNPJ</th>
                <th>Contato</th>
                <th>E-mail</th>
                <th>Endereço</th>
                <th>Ações</th>
              </tr>
            </thead>
            <tbody>
              {items.map(c => (
                <tr key={c.id}>
                  <td>{c.name}</td>
                  <td>{c.company || '-'}</td>
                  <td>{c.document || '-'}</td>
                  <td>{c.phone || '-'}</td>
                  <td>{c.email || '-'}</td>
                  <td>{c.address || '-'}</td>
                  <td className="space-x-2 whitespace-nowrap">
                    <button className="btn2" onClick={() => openWhatsApp(c)}>WhatsApp</button>
                    <button className="btn2" onClick={() => edit(c)}>Alterar</button>
                    <button className="btn-danger" onClick={() => remove(c.id)}>Excluir</button>
                  </td>
                </tr>
              ))}
              {!items.length && <tr><td colSpan={7} className="text-gray-400">Nenhum cliente cadastrado.</td></tr>}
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
          <p className="text-sm text-gray-500 mb-2">
            Envie a logo da loja. O arquivo pode ter até 50MB. Esta imagem será usada nos PDFs gerados pelo sistema, como romaneio e ordem de serviço.
          </p>
          <input className="input" type="file" accept="image/*" onChange={e => handleLogoUpload(e.target.files?.[0])} />
          {uploading && <p className="text-sm text-amber-600 mt-2">Enviando logo...</p>}
          {form.logo_url && (
            <div className="mt-3 flex items-center gap-4">
              <img src={form.logo_url} alt="Logo" className="h-20 rounded-xl border border-gray-300 bg-white p-2" />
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
      {saved && <p className="mt-3 text-sm text-amber-600">Salvo.</p>}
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
    if (!items.length) return <span className="text-gray-400">Sem itens vinculados.</span>

    return (
      <div className="space-y-1">
        {items.map(item => (
          <div key={item.id} className="text-xs text-gray-500">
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
                <p className="text-sm text-gray-500">CPF/CNPJ: {customer.document || '-'}</p>
                <p className="text-sm text-gray-500">Contato: {customer.phone || '-'}</p>
                <p className="text-sm text-gray-500">Endereço: {customer.address || '-'}</p>
                <p className="text-sm text-gray-500">Obs: {customer.notes || '-'}</p>
              </div>

              <button className="btn" onClick={openWhatsApp}>
                Enviar WhatsApp
              </button>
            </div>
          </section>

          <div className="grid md:grid-cols-5 gap-4">
            <div className="card"><p className="text-gray-500">Total gasto</p><strong className="text-2xl">{money(totalSpent)}</strong></div>
            <div className="card"><p className="text-gray-500">Compras</p><strong className="text-2xl">{validSales.length}</strong></div>
            <div className="card"><p className="text-gray-500">Fiado aberto</p><strong className="text-2xl">{money(pendingDebt)}</strong></div>
            <div className="card"><p className="text-gray-500">Pagamentos</p><strong className="text-2xl">{money(paidTotal)}</strong></div>
            <div className="card"><p className="text-gray-500">Última compra</p><strong className="text-xl">{lastPurchase ? brDate(lastPurchase) : '-'}</strong></div>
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
                {!validSales.length && <tr><td colSpan={6} className="text-gray-400">Nenhuma compra encontrada.</td></tr>}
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
                {!orders.length && <tr><td colSpan={5} className="text-gray-400">Nenhuma ordem encontrada.</td></tr>}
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
                  {!financial.filter(f => f.type === 'receber' || f.type === 'fiado').length && <tr><td colSpan={5} className="text-gray-400">Nenhum fiado encontrado.</td></tr>}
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
                  {!financial.filter(f => f.paid_at).length && <tr><td colSpan={4} className="text-gray-400">Nenhum pagamento encontrado.</td></tr>}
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
                  {!reservations.length && <tr><td colSpan={5} className="text-gray-400">Nenhuma reserva encontrada.</td></tr>}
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
                  {!returns.length && <tr><td colSpan={5} className="text-gray-400">Nenhuma troca/devolução encontrada.</td></tr>}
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
                  {!warranties.length && <tr><td colSpan={6} className="text-gray-400">Nenhuma garantia encontrada.</td></tr>}
                </tbody>
              </table>
            </section>
          </div>
        </>
      )}

      {!customer && !loading && (
        <section className="panel">
          <p className="text-gray-500">Selecione um cliente para visualizar o histórico completo.</p>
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
        category: 'Receita de serviços',
        type: 'entrada', payment_method: form.payment_method, amount: paidEntry,
        paid_at: new Date().toISOString()
      })
    }

    if (remaining > 0) {
      await supabase.from('financial_entries').insert({
        user_id, customer_id: form.customer_id || null, service_order_id: saved.id,
        description: `Saldo restante da ${formatOSNumber(saved.os_number)}`,
        category: 'Receita de serviços',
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
              {!filteredOrders.length && <tr><td colSpan={10} className="text-gray-400">Nenhuma ordem encontrada.</td></tr>}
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
      category: 'Receita de vendas',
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
            <p className="text-gray-500">Pix</p>
            <strong>41-98464-8144</strong>
            <p>Abqueila Carmo de Lima</p>
            <p>Banco Itaú</p>
          </div>

          <div className="mini">
            <p className="text-gray-500">Total</p>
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
                    <button className="text-amber-600 hover:underline" onClick={() => goHistory(r.customer_id)}>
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
              {!filtered.length && <tr><td colSpan={7} className="text-gray-400">Nenhum romaneio criado.</td></tr>}
            </tbody>
          </table>
        </div>
      </section>
    </div>
  )
}

// ── Documentos fiscais: cadastro + armazenamento de XML ─────────────────────
function FiscalPage() {
  const [docs, setDocs] = useState<any[]>([])
  const [message, setMessage] = useState('')
  const [loadingXml, setLoadingXml] = useState<string | null>(null)
  const [form, setForm] = useState<any>({
    doc_type: 'NFC-e',
    doc_number: '',
    series: '',
    access_key: '',
    recipient: '',
    amount: '',
    status: 'emitida',
    sale_id: '',
    issued_at: today()
  })

  async function load() {
    const user_id = await getUserId()
    const { data, error } = await supabase
      .from('fiscal_documents')
      .select('*')
      .eq('user_id', user_id)
      .order('created_at', { ascending: false })
    if (error) setMessage(error.message)
    setDocs(data || [])
  }

  useEffect(() => { load() }, [])

  async function save(e: React.FormEvent) {
    e.preventDefault()
    const user_id = await getUserId()
    const { error } = await supabase.from('fiscal_documents').insert({
      user_id,
      doc_type: form.doc_type,
      doc_number: form.doc_number,
      series: form.series,
      access_key: form.access_key,
      recipient: form.recipient,
      amount: Number(form.amount || 0),
      status: form.status,
      sale_id: form.sale_id || null,
      issued_at: form.issued_at ? new Date(`${form.issued_at}T12:00:00`).toISOString() : null
    })
    if (error) return setMessage(error.message)
    setMessage(`Documento ${form.doc_type} nº ${form.doc_number} registrado com sucesso.`)
    setForm({ ...form, doc_number: '', access_key: '', recipient: '', amount: '' })
    await load()
  }

  // Lê um arquivo .xml e anexa ao documento selecionado
  async function anexarXml(doc: any, file: File) {
    setLoadingXml(doc.id)
    try {
      const conteudo = await file.text()
      const { error } = await supabase.from('fiscal_documents')
        .update({ xml_content: conteudo })
        .eq('id', doc.id)
      if (error) throw error
      setMessage(`XML "${file.name}" anexado ao documento nº ${doc.doc_number}.`)
      await load()
    } catch (err: any) {
      setMessage(`Falha ao anexar XML: ${err?.message || err}`)
    } finally {
      setLoadingXml(null)
    }
  }

  function baixarXml(doc: any) {
    if (!doc.xml_content) return setMessage('Este documento não tem XML anexado.')
    const blob = new Blob([doc.xml_content], { type: 'application/xml' })
    const a = document.createElement('a')
    a.href = URL.createObjectURL(blob)
    a.download = `${doc.doc_type}-${doc.doc_number || doc.id}.xml`
    a.click()
    URL.revokeObjectURL(a.href)
  }

  async function remover(doc: any) {
    if (!confirm(`Excluir o documento ${doc.doc_type} nº ${doc.doc_number}?`)) return
    const user_id = await getUserId()
    const { error } = await supabase.from('fiscal_documents').delete().eq('id', doc.id).eq('user_id', user_id)
    if (error) return setMessage(error.message)
    setMessage('Documento excluído.')
    await load()
  }

  const emitidosMes = docs.filter(d => String(d.issued_at || d.created_at).slice(0, 7) === currentMonth())
  const valorMes = emitidosMes.filter(d => d.status === 'emitida').reduce((a, d) => a + Number(d.amount || 0), 0)
  const cancelados = docs.filter(d => d.status === 'cancelada').length
  const comXml = docs.filter(d => !!d.xml_content).length

  return (
    <div className="space-y-4">
      <div className="grid md:grid-cols-4 gap-4">
        <Card title="Emitidos no mês" value={String(emitidosMes.length)} icon={FileText} />
        <Card title="Valor emitido no mês" value={money(valorMes)} icon={Banknote} />
        <Card title="Cancelados" value={String(cancelados)} icon={Trash2} />
        <Card title="XMLs armazenados" value={String(comXml)} icon={Save} />
      </div>

      <div className="panel border-yellow-500/30 text-sm text-gray-500">
        <b className="text-gray-700">Sobre a emissão automática:</b> este módulo registra e armazena seus documentos
        fiscais e XMLs. A emissão automática (assinar e transmitir à SEFAZ) exige integração com um emissor autorizado
        (ex.: Bling, Tiny, Conta Azul ou software fiscal com certificado A1). Quando quiser, podemos plugar a API do
        seu provedor aqui — o registro e o armazenamento de XML já funcionam.
      </div>

      <form onSubmit={save} className="panel">
        <h3>Registrar documento fiscal</h3>
        <div className="grid md:grid-cols-6 gap-3">
          <div>
            <label className="label">Tipo</label>
            <select className="input" value={form.doc_type} onChange={e => setForm({ ...form, doc_type: e.target.value })}>
              <option>NFC-e</option>
              <option>NF-e</option>
              <option>NFS-e</option>
              <option>CT-e</option>
              <option>Cupom fiscal</option>
              <option>Outro</option>
            </select>
          </div>
          <div>
            <label className="label">Número</label>
            <input className="input" placeholder="Ex: 000123" value={form.doc_number} onChange={e => setForm({ ...form, doc_number: e.target.value })} required />
          </div>
          <div>
            <label className="label">Série</label>
            <input className="input" placeholder="Ex: 1" value={form.series} onChange={e => setForm({ ...form, series: e.target.value })} />
          </div>
          <div className="md:col-span-2">
            <label className="label">Chave de acesso</label>
            <input className="input" placeholder="44 dígitos" value={form.access_key} onChange={e => setForm({ ...form, access_key: e.target.value })} />
          </div>
          <div>
            <label className="label">Data emissão</label>
            <input className="input" type="date" value={form.issued_at} onChange={e => setForm({ ...form, issued_at: e.target.value })} />
          </div>
          <div className="md:col-span-2">
            <label className="label">Destinatário</label>
            <input className="input" placeholder="Nome / CNPJ" value={form.recipient} onChange={e => setForm({ ...form, recipient: e.target.value })} />
          </div>
          <div>
            <label className="label">Valor</label>
            <input className="input" type="number" step="0.01" placeholder="0.00" value={form.amount} onChange={e => setForm({ ...form, amount: e.target.value })} />
          </div>
          <div>
            <label className="label">Status</label>
            <select className="input" value={form.status} onChange={e => setForm({ ...form, status: e.target.value })}>
              <option value="emitida">Emitida</option>
              <option value="pendente">Pendente</option>
              <option value="cancelada">Cancelada</option>
            </select>
          </div>
        </div>
        <button className="btn mt-4">Registrar documento</button>
        {message && <p className="mini mt-4">{message}</p>}
      </form>

      <section className="panel">
        <h3>Documentos registrados</h3>
        <div className="overflow-auto">
          <table className="w-full text-sm">
            <thead>
              <tr>
                <th>Tipo</th>
                <th>Número</th>
                <th>Destinatário</th>
                <th>Valor</th>
                <th>Emissão</th>
                <th>Status</th>
                <th>XML</th>
                <th>Ações</th>
              </tr>
            </thead>
            <tbody>
              {docs.map(d => (
                <tr key={d.id}>
                  <td>{d.doc_type}</td>
                  <td>{d.doc_number || '-'}{d.series ? <span className="text-xs text-gray-400"> · série {d.series}</span> : null}</td>
                  <td className="max-w-40 truncate">{d.recipient || '-'}</td>
                  <td>{money(d.amount)}</td>
                  <td>{d.issued_at ? brDate(d.issued_at) : '-'}</td>
                  <td>
                    {d.status === 'emitida' && <span className="tag-green">Emitida</span>}
                    {d.status === 'pendente' && <span className="tag-yellow">Pendente</span>}
                    {d.status === 'cancelada' && <span className="tag-red">Cancelada</span>}
                  </td>
                  <td>{d.xml_content ? <span className="tag-green">Anexado</span> : <span className="text-xs text-gray-400">—</span>}</td>
                  <td className="space-x-2 whitespace-nowrap">
                    <label className="btn2 inline-flex cursor-pointer">
                      {loadingXml === d.id ? 'Anexando…' : 'Anexar XML'}
                      <input type="file" accept=".xml,text/xml,application/xml" className="hidden" disabled={loadingXml === d.id}
                        onChange={e => { const f = e.target.files?.[0]; if (f) anexarXml(d, f); e.target.value = '' }} />
                    </label>
                    {d.xml_content && <button className="btn2" onClick={() => baixarXml(d)}>Baixar XML</button>}
                    <button className="btn-danger" onClick={() => remover(d)}>Excluir</button>
                  </td>
                </tr>
              ))}
              {!docs.length && <tr><td colSpan={8} className="text-gray-400">Nenhum documento fiscal registrado.</td></tr>}
            </tbody>
          </table>
        </div>
      </section>
    </div>
  )
}

// ── Segurança: perfis de acesso ─────────────────────────────────────────────
function SecurityPage() {
  const [roles, setRoles] = useState<any[]>([])
  const [message, setMessage] = useState('')
  const [meuEmail, setMeuEmail] = useState('')
  const [form, setForm] = useState({ email: '', role: 'vendedor', display_name: '' })

  async function load() {
    const user_id = await getUserId()
    const email = String(await getUserEmail() || '').toLowerCase()
    setMeuEmail(email)
    const { data, error } = await supabase.from('user_roles').select('*').order('created_at')
    if (error) setMessage(error.message)
    setRoles(data || [])
    void user_id
  }

  useEffect(() => { load() }, [])

  async function salvar(e: React.FormEvent) {
    e.preventDefault()
    const email = form.email.toLowerCase().trim()
    if (!email) return setMessage('Informe o e-mail do usuário.')
    if (email === meuEmail) return setMessage('Você já é o administrador desta conta — não é possível alterar seu próprio papel aqui.')

    const { error } = await supabase.from('user_roles').upsert({
      email,
      role: form.role,
      display_name: form.display_name
    }, { onConflict: 'email' })
    if (error) return setMessage(error.message)
    setMessage(`Perfil de ${email} salvo como ${ROLE_LABEL[form.role as UserRole]}.`)
    setForm({ email: '', role: 'vendedor', display_name: '' })
    await load()
  }

  async function mudarPapel(row: any, novo: string) {
    const { error } = await supabase.from('user_roles').update({ role: novo }).eq('email', row.email)
    if (error) return setMessage(error.message)
    setMessage(`${row.email} agora é ${ROLE_LABEL[novo as UserRole]}.`)
    await load()
  }

  async function remover(row: any) {
    if (!confirm(`Remover o perfil de ${row.email}? Ele voltará a ter acesso de administrador.`)) return
    const { error } = await supabase.from('user_roles').delete().eq('email', row.email)
    if (error) return setMessage(error.message)
    setMessage('Perfil removido.')
    await load()
  }

  return (
    <div className="space-y-4">
      <div className="panel">
        <h3>Perfis de acesso</h3>
        <p className="text-sm text-gray-500 mb-4">
          Controle quem vê o quê. <b className="text-gray-700">Administrador</b> e <b className="text-gray-700">Gerente</b>
          acessam tudo; <b className="text-gray-700">Vendedor</b> não vê Financeiro/Relatórios/Configurações;
          <b className="text-gray-700"> Estoquista</b> vê apenas Dashboard, Produtos, Ordens e Romaneios.
          Um usuário sem perfil cadastrado é tratado como administrador. Cadastre o e-mail do funcionário <i>antes</i>
          dele entrar pela primeira vez.
        </p>
        <ul className="mb-4 grid gap-2 sm:grid-cols-2 xl:grid-cols-4">
          {(Object.keys(ROLE_LABEL) as UserRole[]).map(r => (
            <li key={r} className="mini">
              <b className="text-amber-600">{ROLE_LABEL[r]}</b>
              <p className="text-xs text-gray-400 mt-1">
                {r === 'admin' && 'Acesso total, inclui segurança e fiscal'}
                {r === 'gerente' && 'Acesso total às operações'}
                {r === 'vendedor' && 'PDV, clientes, produtos, ordens'}
                {r === 'estoquista' && 'Produtos, ordens, romaneios'}
              </p>
            </li>
          ))}
        </ul>

        <form onSubmit={salvar} className="grid md:grid-cols-4 gap-3">
          <div>
            <label className="label">E-mail do funcionário</label>
            <input className="input" type="email" placeholder="funcionario@loja.com" value={form.email} onChange={e => setForm({ ...form, email: e.target.value })} required />
          </div>
          <div>
            <label className="label">Nome (opcional)</label>
            <input className="input" placeholder="Ex: Maria" value={form.display_name} onChange={e => setForm({ ...form, display_name: e.target.value })} />
          </div>
          <div>
            <label className="label">Perfil</label>
            <select className="input" value={form.role} onChange={e => setForm({ ...form, role: e.target.value })}>
              <option value="gerente">Gerente</option>
              <option value="vendedor">Vendedor</option>
              <option value="estoquista">Estoquista</option>
              <option value="admin">Administrador</option>
            </select>
          </div>
          <div className="flex items-end">
            <button className="btn w-full">Salvar perfil</button>
          </div>
        </form>
        {message && <p className="mini mt-4">{message}</p>}
      </div>

      <section className="panel">
        <h3>Perfis cadastrados</h3>
        <div className="overflow-auto">
          <table className="w-full text-sm">
            <thead>
              <tr><th>E-mail</th><th>Nome</th><th>Perfil atual</th><th>Ações</th></tr>
            </thead>
            <tbody>
              {roles.map(r => (
                <tr key={r.email}>
                  <td>{r.email}{r.email === meuEmail ? <span className="tag-green ml-2">você</span> : null}</td>
                  <td>{r.display_name || '-'}</td>
                  <td>
                    {r.email === meuEmail
                      ? <b className="text-amber-600">{ROLE_LABEL[(r.role || 'admin') as UserRole] || r.role}</b>
                      : (
                        <select className="input min-h-0 py-1 text-xs" value={r.role} onChange={e => mudarPapel(r, e.target.value)}>
                          <option value="admin">Administrador</option>
                          <option value="gerente">Gerente</option>
                          <option value="vendedor">Vendedor</option>
                          <option value="estoquista">Estoquista</option>
                        </select>
                      )}
                  </td>
                  <td>
                    {r.email !== meuEmail && (
                      <button className="btn-danger" onClick={() => remover(r)}>Remover</button>
                    )}
                  </td>
                </tr>
              ))}
              {!roles.length && <tr><td colSpan={4} className="text-gray-400">Nenhum perfil extra cadastrado — todos os usuários são administradores.</td></tr>}
            </tbody>
          </table>
        </div>
      </section>

      <section className="panel">
        <h3>Proteção de dados</h3>
        <ul className="space-y-2 text-sm text-gray-500">
          <li>• Dados isolados por usuário (RLS no Supabase) — cada conta só vê as próprias tabelas.</li>
          <li>• Perfis de acesso com princípio do menor privilégio: cada função enxerga só o necessário.</li>
          <li>• Alterações de papel entram em vigor no próximo carregamento da página do funcionário.</li>
          <li>• XMLs fiscais armazenados no banco, vinculados ao usuário dono.</li>
        </ul>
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
  const [role, setRole] = useState<UserRole>('admin')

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

      const r = await getMyRole()
      if (mounted) setRole(r)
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

  if (loading) return <main className="min-h-screen bg-gray-100 text-gray-900 flex items-center justify-center">Carregando...</main>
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
    configuracoes: 'Configurações',
    fiscal: 'Documentos Fiscais',
    seguranca: 'Segurança e Perfis',
    cv_orcamentos: 'Orçamentos (Comunicação Visual)',
    cv_os: 'OS Produção',
    cv_kanban: 'Kanban de Produção',
    cv_entregas: 'Entregas / Instalação',
    cv_precificacao: 'Precificação',
    cv_materiais: 'Materiais / Estoque'
  }

  // Bloqueio por perfil: se a página não é permitida, volta para o dashboard
  const paginasPermitidas = ROLE_PAGES[role]
  const pageEfetiva: Page = paginasPermitidas && !paginasPermitidas.includes(page) ? 'dashboard' : page

  return (
    <div className="flex min-h-screen w-full overflow-x-hidden bg-gray-100 text-gray-900">
      <Sidebar
        page={pageEfetiva}
        setPage={setPage}
        collapsed={menuCollapsed}
        setCollapsed={setMenuCollapsed}
        mobileOpen={mobileMenuOpen}
        setMobileOpen={setMobileMenuOpen}
        storeName={storeName}
        role={role}
      />
      <main className="min-w-0 flex-1 overflow-x-hidden">
        <Header title={titles[pageEfetiva]} onOpenMenu={() => setMobileMenuOpen(true)} />
        <div className="w-full max-w-full p-3 sm:p-4 lg:p-6">
          {pageEfetiva === 'dashboard' && <Dashboard />}
          {pageEfetiva === 'caixa' && <CashPage />}
          {pageEfetiva === 'pdv' && <PDVPage />}
          {pageEfetiva === 'ordens' && <ServiceOrdersPage />}
          {pageEfetiva === 'financeiro' && <FinancePage />}
          {pageEfetiva === 'relatorios' && <ReportsPage />}
          {pageEfetiva === 'produtos' && <ProductsPage />}
          {pageEfetiva === 'clientes' && <CustomersPage />}
          {pageEfetiva === 'romaneios' && <RomaneiosPage setPageFromRomaneio={setPage} />}
          {pageEfetiva === 'ordens_servico' && <ServiceOrdersPage />}
          {pageEfetiva === 'historico_cliente' && <CustomerHistoryPage />}
          {pageEfetiva === 'configuracoes' && <SettingsPage />}
          {pageEfetiva === 'fiscal' && <FiscalPage />}
          {pageEfetiva === 'seguranca' && <SecurityPage />}
          {pageEfetiva === 'cv_orcamentos' && <CvOrcamentos />}
          {pageEfetiva === 'cv_os' && <CvOsProducao />}
          {pageEfetiva === 'cv_kanban' && <CvKanban />}
          {pageEfetiva === 'cv_entregas' && <CvEntregas />}
          {pageEfetiva === 'cv_precificacao' && <CvPrecificacao />}
          {pageEfetiva === 'cv_materiais' && <CvMateriais />}
        </div>
      </main>
    </div>
  )
}

function Root() {
  const path = window.location.pathname.toLowerCase()
  if (path.startsWith('/portal')) return <PortalTerceiro />
  return <App />
}

createRoot(document.getElementById('root')!).render(<Root />)
