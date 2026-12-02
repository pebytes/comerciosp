// ── Planilha de estoque (CSV/Excel) ──────────────────────────────────────────
// Exporta produtos para CSV (formato Excel pt-BR: ';' e vírgula decimal)
// e importa de volta, atualizando/criando produtos no Supabase.

import * as XLSX from 'xlsx'

export type ProdutoPlanilha = {
  id?: string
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

function normalizarTexto(v: any): string {
  return String(v ?? '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .trim()
    .replace(/\s+/g, ' ')
}

// Aceita "25,50", "1.234,56", "25.50", "R$ 10,00", "1,234", número puro...
// Ponto/vírgula com 3 dígitos = separador de milhar; senão = decimal.
export function parseNumeroPlanilha(v: any): number | null {
  if (v === null || v === undefined) return null
  if (typeof v === 'number') return Number.isFinite(v) ? v : null
  let s = String(v).trim().replace(/R\$/gi, '').replace(/\s+/g, '')
  if (!s) return null

  const temVirgula = s.includes(',')
  const temPonto = s.includes('.')
  if (temVirgula && temPonto) {
    if (s.lastIndexOf(',') > s.lastIndexOf('.')) s = s.replace(/\./g, '').replace(',', '.') // pt-BR
    else s = s.replace(/,/g, '') // en-US
  } else if (temVirgula) {
    s = /^-?\d{1,3}(,\d{3})+$/.test(s) ? s.replace(/,/g, '') : s.replace(',', '.') // milhar vs decimal
  } else if (temPonto && /^-?\d{1,3}(\.\d{3})+$/.test(s)) {
    s = s.replace(/\./g, '') // milhar: 1.234 → 1234
  }

  const n = Number(s)
  return Number.isFinite(n) ? n : null
}

export function parseAtivoPlanilha(v: any): boolean | null {
  if (v === null || v === undefined || String(v).trim() === '') return null
  if (typeof v === 'boolean') return v
  const t = normalizarTexto(v)
  if (['sim', 's', 'true', '1', 'x', 'ativo'].includes(t)) return true
  if (['nao', 'n', 'false', '0', 'inativo'].includes(t)) return false
  return null
}

function escapeCsvCelula(v: any): string {
  const s = String(v ?? '')
  return /[;"\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s
}

function formatarNumero(v: any, comDecimais: boolean): string {
  const n = Number(v || 0)
  const s = comDecimais ? n.toFixed(2) : (Number.isInteger(n) ? String(n) : n.toFixed(2))
  return s.replace('.', ',')
}

export function montarCsvProdutos(produtos: ProdutoPlanilha[]): string {
  const cabecalho = [
    'ID', 'Nome', 'Código', 'Barras', 'Marca',
    'Estoque', 'Valor pago', 'Valor venda', 'Estoque mínimo', 'Ativo'
  ]
  const linhas = produtos.map(p => [
    p.id ?? '',
    p.name,
    p.product_code ?? '',
    p.barcode ?? '',
    p.brand ?? '',
    formatarNumero(p.stock, false),
    formatarNumero(p.cost_price, true),
    formatarNumero(p.sale_price, true),
    formatarNumero(p.min_stock, false),
    p.is_active === false ? 'Não' : 'Sim'
  ].map(escapeCsvCelula).join(';'))

  // BOM UTF-8 + ';' + CRLF = Excel pt-BR abre direto com acentos e decimais
  return '\uFEFF' + [cabecalho.join(';'), ...linhas].join('\r\n') + '\r\n'
}

export function parseCsvTexto(texto: string): string[][] {
  const primeira = texto.split(/\r?\n/, 1)[0] || ''
  const nPontoEVirgula = (primeira.match(/;/g) || []).length
  const nVirgula = (primeira.match(/,/g) || []).length
  const delim = nPontoEVirgula >= nVirgula ? ';' : ','

  const linhas: string[][] = []
  let linha: string[] = []
  let campo = ''
  let entreAspas = false

  for (let i = 0; i < texto.length; i++) {
    const c = texto[i]
    if (entreAspas) {
      if (c === '"') {
        if (texto[i + 1] === '"') { campo += '"'; i++ }
        else entreAspas = false
      } else campo += c
    } else if (c === '"') {
      entreAspas = true
    } else if (c === delim) {
      linha.push(campo); campo = ''
    } else if (c === '\n') {
      linha.push(campo); linhas.push(linha); linha = []; campo = ''
    } else if (c !== '\r') {
      campo += c
    }
  }
  if (campo !== '' || linha.length) { linha.push(campo); linhas.push(linha) }
  return linhas
}

// Excel pt-BR salva CSV em ANSI; exportamos UTF-8 com BOM. Detecta os dois.
export async function lerTextoPlanilha(file: File): Promise<string> {
  const buf = new Uint8Array(await file.arrayBuffer())
  if (buf[0] === 0xEF && buf[1] === 0xBB && buf[2] === 0xBF) {
    return new TextDecoder('utf-8').decode(buf).replace(/^\uFEFF/, '')
  }
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(buf)
  } catch {
    return new TextDecoder('windows-1252').decode(buf)
  }
}

export async function lerLinhasPlanilha(file: File): Promise<any[][]> {
  if (/\.(xlsx|xls)$/i.test(file.name)) {
    const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' })
    const ws = wb.Sheets[wb.SheetNames[0]]
    if (!ws) return []
    return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' }) as any[][]
  }
  return parseCsvTexto(await lerTextoPlanilha(file))
}

const ALIASES: Record<string, string[]> = {
  id: ['id', 'identificador'],
  nome: ['nome', 'name', 'produto', 'product'],
  codigo: ['codigo', 'cod', 'codigo do produto', 'product_code', 'product code'],
  barras: ['barras', 'barcode', 'codigo de barras', 'ean', 'gtin'],
  marca: ['marca', 'brand'],
  estoque: ['estoque', 'quantidade', 'qtd', 'stock'],
  valor_pago: ['valor pago', 'custo', 'preco pago', 'valor de compra', 'cost_price', 'cost price'],
  valor_venda: ['valor venda', 'valor de venda', 'preco', 'preco de venda', 'valor final', 'sale_price', 'sale price'],
  estoque_minimo: ['estoque minimo', 'minimo', 'min stock', 'min_stock'],
  ativo: ['ativo', 'active', 'is_active', 'situacao']
}

// Retorna índice da coluna para cada campo; -1 quando a coluna não existe.
export function mapearColunas(cabecalho: any[]): Record<string, number> {
  const norm = cabecalho.map(normalizarTexto)
  const out: Record<string, number> = {}
  for (const [campo, lista] of Object.entries(ALIASES)) {
    out[campo] = norm.findIndex(h => lista.includes(h))
  }
  return out
}
