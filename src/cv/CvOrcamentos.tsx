import { useEffect, useMemo, useState } from 'react'
import { supabase } from '../lib/supabase'
import jsPDF from 'jspdf'

function money(v: any) {
  return Number(v || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })
}
function brNumber(v: any) {
  return Number(String(v ?? '').replace(/\./g, '').replace(',', '.')) || 0
}
function today() {
  return new Date().toISOString().slice(0, 10)
}
function brDate(v?: string | null) {
  if (!v) return '-'
  const [y, m, d] = String(v).slice(0, 10).split('-')
  return y && m && d ? `${d}/${m}/${y}` : '-'
}
async function getUserId() {
  const { data } = await supabase.auth.getUser()
  return data.user?.id || ''
}
function statusTag(s: string) {
  if (['Aprovado', 'Convertido'].includes(s)) return 'tag-green'
  if (['Recusado', 'Cancelado'].includes(s)) return 'tag-red'
  return 'tag-yellow'
}

function normalizeItems(r: any) {
  if (Array.isArray(r.quote_items) && r.quote_items.length) {
    return r.quote_items.map((item: any) => ({
      ...item,
      pricing_type: item.pricing_type || 'm2',
      quantity: Number(item.quantity || 1) || 1,
      unit_price: item.unit_price || item.price_m2 || 0
    }))
  }
  return [{
    service_name: r.service_name || r.service || 'Serviço',
    pricing_type: r.pricing_type || 'm2',
    quantity: Number(r.quantity || 1) || 1,
    width_cm: Number(r.width_cm || 0) || Number(r.width_m || 0) * 100,
    height_cm: Number(r.height_cm || 0) || Number(r.height_m || 0) * 100,
    area_m2: Number(r.area_m2 || 0),
    price_m2: r.price_m2 || 0,
    unit_price: r.unit_price || r.price_m2 || 0,
    estimated_price: r.estimated_price || 0,
    observation: r.description || null
  }]
}

function totalQuote(r: any) {
  return normalizeItems(r).reduce((sum: number, item: any) => sum + Number(item.estimated_price || 0), 0) || Number(r.estimated_price || 0)
}

function formatCm(v: any) { return `${Number(v || 0).toFixed(0)}cm` }
function itemDetails(item: any) {
  const quantity = Number(item.quantity || 1) || 1
  if (item.pricing_type === 'quantity') return `Qtd: ${quantity} (por quantidade)`
  return `Qtd: ${quantity} | ${formatCm(item.width_cm)} x ${formatCm(item.height_cm)} | ${Number(item.area_m2 || 0).toFixed(2)} m²`
}

type QuoteItem = {
  service_name: string
  pricing_type: string
  quantity: string
  width_cm: string
  height_cm: string
  estimated_price: string
  observation: string
  unit_price: number
}

const emptyItem = (): QuoteItem => ({
  service_name: '',
  pricing_type: 'm2',
  quantity: '1',
  width_cm: '0',
  height_cm: '0',
  estimated_price: '0',
  observation: '',
  unit_price: 0
})

const emptyForm = {
  id: '',
  quote_number: '',
  customer_name: '',
  phone: '',
  email: '',
  project_name: '',
  description: '',
  status: 'Novo',
  items: [emptyItem()] as QuoteItem[]
}

async function nextQuoteNumber() {
  const { data } = await supabase.from('public_quotes').select('quote_number').order('created_at', { ascending: false }).limit(50)
  let max = 0
  for (const r of data || []) {
    const m = String(r.quote_number || '').match(/(\d+)/)
    if (m) max = Math.max(max, Number(m[1]))
  }
  return `ORC-${String(max + 1).padStart(4, '0')}`
}

async function nextProductionOsNumber() {
  const { data } = await supabase.from('production_orders').select('os_number').order('created_at', { ascending: false }).limit(50)
  let max = 0
  for (const r of data || []) {
    const m = String(r.os_number || '').match(/(\d+)/)
    if (m) max = Math.max(max, Number(m[1]))
  }
  return `CV-${String(max + 1).padStart(4, '0')}`
}

export default function CvOrcamentos() {
  const [rows, setRows] = useState<any[]>([])
  const [customers, setCustomers] = useState<any[]>([])
  const [prices, setPrices] = useState<any[]>([])
  const [msg, setMsg] = useState('')
  const [loading, setLoading] = useState(false)
  const [search, setSearch] = useState('')
  const [statusFilter, setStatusFilter] = useState('')
  const [showForm, setShowForm] = useState(false)
  const [form, setForm] = useState<any>(emptyForm)

  useEffect(() => { load() }, [])

  async function load() {
    setLoading(true)
    const user_id = await getUserId()

    let qQuotes = supabase.from('public_quotes').select('*').order('created_at', { ascending: false })
    let qCust = supabase.from('customers').select('id,name,phone,address').order('name')
    let qPrices = supabase.from('service_prices').select('*').eq('active', true).order('name')
    if (user_id) { qQuotes = qQuotes.eq('user_id', user_id); qCust = qCust.eq('user_id', user_id); qPrices = qPrices.eq('user_id', user_id) }

    const [qr, cr, pr] = await Promise.all([qQuotes, qCust, qPrices])
    if (qr.error) {
      const r2 = await supabase.from('public_quotes').select('*').order('created_at', { ascending: false })
      setRows(r2.data || [])
    } else {
      setRows(qr.data || [])
    }
    if (cr.error) {
      const r2 = await supabase.from('customers').select('id,name,phone,address').order('name')
      setCustomers(r2.data || [])
    } else {
      setCustomers(cr.data || [])
    }
    if (pr.error) {
      const r2 = await supabase.from('service_prices').select('*').eq('active', true).order('name')
      setPrices(r2.data || [])
    } else {
      setPrices(pr.data || [])
    }
    setLoading(false)
  }

  const filtered = useMemo(() => {
    const q = search.toLowerCase().trim()
    return rows.filter(r => {
      const text = [r.quote_number, r.customer_name, r.company, r.phone, r.email, r.project_name, r.description, JSON.stringify(r.quote_items || [])].join(' ').toLowerCase()
      if (q && !text.includes(q)) return false
      if (statusFilter && (r.status || 'Novo') !== statusFilter) return false
      return true
    })
  }, [rows, search, statusFilter])

  async function openNew() {
    const quote_number = await nextQuoteNumber()
    setForm({ ...emptyForm, quote_number, items: [emptyItem()] })
    setShowForm(true)
    setMsg('')
    window.scrollTo({ top: 0, behavior: 'smooth' })
  }

  function openEdit(r: any) {
    const items = normalizeItems(r).map((item: any) => ({
      service_name: item.service_name || 'Serviço',
      pricing_type: item.pricing_type || 'm2',
      quantity: String(item.quantity || 1),
      width_cm: String(item.width_cm || 0),
      height_cm: String(item.height_cm || 0),
      estimated_price: String(item.estimated_price || 0),
      observation: item.observation || '',
      unit_price: Number(item.unit_price || item.price_m2 || 0)
    }))
    setForm({
      id: r.id,
      quote_number: r.quote_number || '',
      customer_name: r.customer_name || r.company || '',
      phone: r.phone || '',
      email: r.email || '',
      project_name: r.project_name || '',
      description: r.description || '',
      status: r.status || 'Novo',
      items: items.length ? items : [emptyItem()]
    })
    setShowForm(true)
    setMsg('Editando orçamento.')
    window.scrollTo({ top: 0, behavior: 'smooth' })
  }

  function updateItem(index: number, patch: Partial<QuoteItem>) {
    setForm((prev: any) => {
      const items = [...prev.items]
      items[index] = { ...items[index], ...patch }
      // auto-calc quando m2
      const it = items[index]
      if (it.pricing_type === 'm2') {
        const area = (brNumber(it.width_cm) / 100) * (brNumber(it.height_cm) / 100)
        const qty = Math.max(brNumber(it.quantity) || 1, 1)
        const unit = Number(it.unit_price || 0)
        if (unit > 0) items[index].estimated_price = String((area * qty * unit).toFixed(2))
      } else {
        const qty = Math.max(brNumber(it.quantity) || 1, 1)
        const unit = Number(it.unit_price || 0)
        if (unit > 0) items[index].estimated_price = String((qty * unit).toFixed(2))
      }
      return { ...prev, items }
    })
  }

  function applyPrice(index: number, serviceName: string) {
    const p = prices.find(x => x.name === serviceName)
    if (!p) {
      updateItem(index, { service_name: serviceName })
      return
    }
    updateItem(index, {
      service_name: p.name,
      pricing_type: p.pricing_type || 'm2',
      unit_price: Number(p.price_m2_final || 0)
    })
  }

  function addItem() {
    setForm((prev: any) => ({ ...prev, items: [...prev.items, emptyItem()] }))
  }
  function removeItem(index: number) {
    setForm((prev: any) => {
      const items = [...prev.items]
      if (items.length <= 1) return { ...prev, items: [emptyItem()] }
      items.splice(index, 1)
      return { ...prev, items }
    })
  }

  async function save(e: React.FormEvent) {
    e.preventDefault()
    setMsg('')
    const user_id = await getUserId()
    const items = (form.items || []).map((item: QuoteItem) => {
      const width = brNumber(item.width_cm)
      const height = brNumber(item.height_cm)
      const quantity = Math.max(brNumber(item.quantity) || 1, 1)
      const area = (width / 100) * (height / 100)
      const estimated = brNumber(item.estimated_price)
      return {
        service_name: item.service_name || 'Serviço',
        pricing_type: item.pricing_type || 'm2',
        quantity,
        width_cm: width,
        height_cm: height,
        width_m: width / 100,
        height_m: height / 100,
        area_m2: area,
        unit_price: Number(item.unit_price || 0),
        price_m2: Number(item.unit_price || 0),
        estimated_price: estimated,
        observation: item.observation || null
      }
    })
    const total = items.reduce((s: number, it: any) => s + Number(it.estimated_price || 0), 0)
    const first = items[0] || {}
    const payload: any = {
      quote_number: form.quote_number || await nextQuoteNumber(),
      client_name: form.customer_name,
      company: form.customer_name,
      phone: form.phone || null,
      email: form.email || null,
      project_name: form.project_name || null,
      description: form.description || null,
      status: form.status || 'Novo',
      quote_items: items,
      service_name: first.service_name || null,
      pricing_type: first.pricing_type || 'm2',
      quantity: first.quantity || 1,
      width_cm: first.width_cm || 0,
      height_cm: first.height_cm || 0,
      width_m: first.width_m || 0,
      height_m: first.height_m || 0,
      area_m2: first.area_m2 || 0,
      unit_price: first.unit_price || 0,
      price_m2: first.price_m2 || 0,
      estimated_price: total
    }
    if (user_id) payload.user_id = user_id

    const res = form.id
      ? await supabase.from('public_quotes').update(payload).eq('id', form.id)
      : await supabase.from('public_quotes').insert(payload)

    if (res.error) { setMsg('Erro ao salvar orçamento: ' + res.error.message); return }
    setMsg(form.id ? 'Orçamento atualizado.' : 'Orçamento criado.')
    setShowForm(false)
    setForm(emptyForm)
    load()
  }

  async function updateStatus(id: string, status: string) {
    await supabase.from('public_quotes').update({ status }).eq('id', id)
    load()
  }

  async function remove(id: string) {
    if (!confirm('Excluir este orçamento?')) return
    await supabase.from('public_quotes').delete().eq('id', id)
    load()
  }

  async function convertToProductionOrder(r: any) {
    if (!confirm('Converter este orçamento em OS de Produção?')) return
    setLoading(true)
    setMsg('')
    try {
      const user_id = await getUserId()
      const os_number = await nextProductionOsNumber()
      const items = normalizeItems(r)
      const total = items.reduce((s: number, it: any) => s + Number(it.estimated_price || 0), 0)
      const first = items[0] || {}

      // tenta achar cliente pelo telefone
      let customer_id: string | null = null
      if (r.phone) {
        const found = customers.find(c => String(c.phone || '').replace(/\D/g, '') === String(r.phone || '').replace(/\D/g, '') && c.phone)
        if (found) customer_id = found.id
      }

      const payload: any = {
        os_number,
        customer_id,
        customer_name: r.customer_name || r.company || 'Cliente',
        phone: r.phone || null,
        service: first.service_name || r.service_name || 'Serviço',
        service_type: first.service_name || r.service_name || 'Serviço',
        description: r.description || null,
        quote_items: items,
        estimated_price: total,
        status: 'Entrada',
        priority: 'Média',
        source: 'Orçamento CV',
        quote_number: r.quote_number || null,
        created_at: new Date().toISOString()
      }
      if (user_id) payload.user_id = user_id

      const { error } = await supabase.from('production_orders').insert(payload)
      if (error) throw new Error(error.message)

      await supabase.from('public_quotes').update({ status: 'Convertido', converted_os_number: os_number }).eq('id', r.id)
      setMsg(`Orçamento convertido em ${os_number} (OS Produção).`)
      load()
    } catch (err: any) {
      setMsg('Erro ao converter: ' + (err.message || err))
    } finally {
      setLoading(false)
    }
  }

  function pdfQuote(r: any) {
    const doc = new jsPDF()
    const items = normalizeItems(r)
    const total = totalQuote(r)
    const pageW = doc.internal.pageSize.getWidth()

    doc.setFillColor(250, 204, 21)
    doc.rect(0, 0, pageW, 28, 'F')
    doc.setTextColor(17, 24, 39)
    doc.setFont('helvetica', 'bold')
    doc.setFontSize(18)
    doc.text('ORÇAMENTO - COMUNICAÇÃO VISUAL', 14, 17)

    doc.setFontSize(10)
    doc.setFont('helvetica', 'normal')
    doc.setTextColor(60, 60, 60)
    doc.text(`Nº: ${r.quote_number || '-'}`, 14, 38)
    doc.text(`Data: ${brDate(String(r.created_at || '').slice(0, 10))}`, 14, 44)
    doc.text(`Status: ${r.status || 'Novo'}`, 14, 50)

    doc.setTextColor(17, 24, 39)
    doc.setFont('helvetica', 'bold')
    doc.text('Cliente', 14, 62)
    doc.setFont('helvetica', 'normal')
    doc.text(`${r.customer_name || r.company || '-'}`, 14, 68)
    doc.text(`Telefone: ${r.phone || '-'}  E-mail: ${r.email || '-'}`, 14, 74)
    if (r.project_name) doc.text(`Projeto: ${r.project_name}`, 14, 80)

    let y = r.project_name ? 92 : 86
    doc.setFont('helvetica', 'bold')
    doc.text('Itens / Serviços', 14, y)
    y += 6
    doc.setFont('helvetica', 'normal')
    doc.setFontSize(9)
    items.forEach((item: any, idx: number) => {
      const lines = doc.splitTextToSize(`${idx + 1}. ${item.service_name || 'Serviço'} — ${itemDetails(item)}${item.observation ? ` | Obs: ${item.observation}` : ''}`, pageW - 70)
      if (y > 270) { doc.addPage(); y = 20 }
      doc.text(lines, 14, y)
      doc.text(money(item.estimated_price), pageW - 14, y, { align: 'right' })
      y += lines.length * 5 + 3
    })

    y += 4
    if (y > 270) { doc.addPage(); y = 20 }
    doc.setDrawColor(200, 200, 200)
    doc.line(14, y, pageW - 14, y)
    y += 8
    doc.setFontSize(12)
    doc.setFont('helvetica', 'bold')
    doc.text('TOTAL:', 14, y)
    doc.text(money(total), pageW - 14, y, { align: 'right' })

    if (r.description) {
      y += 12
      if (y > 260) { doc.addPage(); y = 20 }
      doc.setFontSize(10)
      doc.text('Observações:', 14, y)
      y += 6
      doc.setFont('helvetica', 'normal')
      const obs = doc.splitTextToSize(String(r.description), pageW - 28)
      doc.text(obs, 14, y)
    }

    doc.save(`orcamento-${r.quote_number || 'cv'}.pdf`)
  }

  return (
    <div className="space-y-4">
      <div className="panel">
        <div className="mb-4 flex flex-col gap-3 md:flex-row md:items-end md:justify-between">
          <div>
            <h3 className="mb-1">Orçamentos (Comunicação Visual)</h3>
            <p className="text-sm text-gray-500">Crie, aprove e converta orçamentos em OS de Produção.</p>
          </div>
          <div className="flex flex-wrap gap-2">
            <button className="btn2" onClick={load}>{loading ? 'Atualizando...' : 'Atualizar'}</button>
            <button className="btn" onClick={openNew}>+ Novo orçamento</button>
          </div>
        </div>

        {msg && <p className="mb-3 rounded-xl bg-yellow-50 p-3 text-sm text-yellow-800">{msg}</p>}

        <div className="grid gap-3 md:grid-cols-3">
          <div>
            <label className="label">Buscar</label>
            <input className="input" placeholder="Cliente, nº, projeto..." value={search} onChange={e => setSearch(e.target.value)} />
          </div>
          <div>
            <label className="label">Status</label>
            <select className="input" value={statusFilter} onChange={e => setStatusFilter(e.target.value)}>
              <option value="">Todos</option>
              <option>Novo</option>
              <option>Em análise</option>
              <option>Aprovado</option>
              <option>Recusado</option>
              <option>Convertido</option>
            </select>
          </div>
          <div className="flex items-end">
            <div className="text-sm text-gray-500">{filtered.length} orçamento(s)</div>
          </div>
        </div>
      </div>

      {showForm && (
        <div className="panel">
          <div className="mb-4 flex items-center justify-between gap-3">
            <h3 className="mb-0">{form.id ? `Editar orçamento ${form.quote_number}` : 'Novo orçamento'}</h3>
            <button className="btn2" type="button" onClick={() => { setShowForm(false); setForm(emptyForm) }}>Fechar</button>
          </div>

          <form onSubmit={save} className="space-y-4">
            <div className="grid gap-3 md:grid-cols-4">
              <div>
                <label className="label">Número</label>
                <input className="input" value={form.quote_number} onChange={e => setForm({ ...form, quote_number: e.target.value })} />
              </div>
              <div>
                <label className="label">Cliente</label>
                <input className="input" list="cv-customers-list" placeholder="Nome do cliente" value={form.customer_name} onChange={e => setForm({ ...form, customer_name: e.target.value })} />
                <datalist id="cv-customers-list">
                  {customers.map(c => <option key={c.id} value={c.name} />)}
                </datalist>
              </div>
              <div>
                <label className="label">Telefone</label>
                <input className="input" value={form.phone} onChange={e => setForm({ ...form, phone: e.target.value })} />
              </div>
              <div>
                <label className="label">Status</label>
                <select className="input" value={form.status} onChange={e => setForm({ ...form, status: e.target.value })}>
                  <option>Novo</option>
                  <option>Em análise</option>
                  <option>Aprovado</option>
                  <option>Recusado</option>
                  <option>Convertido</option>
                </select>
              </div>
              <div>
                <label className="label">E-mail</label>
                <input className="input" value={form.email} onChange={e => setForm({ ...form, email: e.target.value })} />
              </div>
              <div className="md:col-span-2">
                <label className="label">Projeto / Descrição curta</label>
                <input className="input" placeholder="Ex: Fachada loja, banner promoção..." value={form.project_name} onChange={e => setForm({ ...form, project_name: e.target.value })} />
              </div>
            </div>

            <div className="rounded-2xl border border-gray-200 p-4">
              <div className="mb-3 flex items-center justify-between gap-3">
                <p className="font-bold text-gray-800">Itens do orçamento</p>
                <button type="button" className="btn2" onClick={addItem}>+ Adicionar item</button>
              </div>

              <div className="space-y-3">
                {form.items.map((item: QuoteItem, idx: number) => (
                  <div key={idx} className="grid gap-3 rounded-xl border border-gray-100 bg-gray-50 p-3 md:grid-cols-6">
                    <div className="md:col-span-2">
                      <label className="label">Serviço</label>
                      <input className="input" list="cv-prices-list" placeholder="Ex: Lona, Adesivo..." value={item.service_name} onChange={e => applyPrice(idx, e.target.value)} />
                    </div>
                    <div>
                      <label className="label">Tipo</label>
                      <select className="input" value={item.pricing_type} onChange={e => updateItem(idx, { pricing_type: e.target.value })}>
                        <option value="m2">Por m²</option>
                        <option value="quantity">Por quantidade</option>
                      </select>
                    </div>
                    <div>
                      <label className="label">Qtd</label>
                      <input className="input" value={item.quantity} onChange={e => updateItem(idx, { quantity: e.target.value })} />
                    </div>
                    <div>
                      <label className="label">Largura (cm)</label>
                      <input className="input" value={item.width_cm} onChange={e => updateItem(idx, { width_cm: e.target.value })} disabled={item.pricing_type === 'quantity'} />
                    </div>
                    <div>
                      <label className="label">Altura (cm)</label>
                      <input className="input" value={item.height_cm} onChange={e => updateItem(idx, { height_cm: e.target.value })} disabled={item.pricing_type === 'quantity'} />
                    </div>
                    <div>
                      <label className="label">Valor unit. (R$)</label>
                      <input className="input" value={String(item.unit_price ?? 0)} onChange={e => updateItem(idx, { unit_price: brNumber(e.target.value) })} />
                    </div>
                    <div>
                      <label className="label">Valor item (R$)</label>
                      <input className="input" value={item.estimated_price} onChange={e => updateItem(idx, { estimated_price: e.target.value })} />
                    </div>
                    <div className="md:col-span-3">
                      <label className="label">Observação do item</label>
                      <input className="input" value={item.observation} onChange={e => updateItem(idx, { observation: e.target.value })} />
                    </div>
                    <div className="flex items-end">
                      <button type="button" className="btn-danger w-full" onClick={() => removeItem(idx)}>Remover item</button>
                    </div>
                  </div>
                ))}
              </div>
              <datalist id="cv-prices-list">
                {prices.map(p => <option key={p.id} value={p.name} />)}
              </datalist>

              <div className="mt-4 flex justify-end text-sm">
                <p className="font-bold">Total: <span className="text-lg">{money((form.items || []).reduce((s: number, it: QuoteItem) => s + brNumber(it.estimated_price), 0))}</span></p>
              </div>
            </div>

            <div>
              <label className="label">Observações gerais</label>
              <textarea className="input" rows={3} value={form.description} onChange={e => setForm({ ...form, description: e.target.value })} />
            </div>

            <div className="flex flex-wrap gap-2">
              <button className="btn" type="submit">{form.id ? 'Salvar alterações' : 'Criar orçamento'}</button>
              <button type="button" className="btn2" onClick={() => { setShowForm(false); setForm(emptyForm) }}>Cancelar</button>
            </div>
          </form>
        </div>
      )}

      <div className="panel overflow-x-auto">
        <table className="w-full min-w-[980px] text-sm">
          <thead>
            <tr>
              <th>Nº</th>
              <th>Cliente</th>
              <th>Projeto / Serviços</th>
              <th>Total</th>
              <th>Status</th>
              <th>Data</th>
              <th>Ações</th>
            </tr>
          </thead>
          <tbody>
            {filtered.map(r => {
              const items = normalizeItems(r)
              return (
                <tr key={r.id}>
                  <td>
                    <div className="font-bold">{r.quote_number || '-'}</div>
                    {r.converted_os_number && <div className="text-xs text-green-700">OS: {r.converted_os_number}</div>}
                  </td>
                  <td>
                    <div className="font-semibold">{r.customer_name || r.company || '-'}</div>
                    <div className="text-xs text-gray-500">{r.phone || ''}</div>
                  </td>
                  <td>
                    <div className="font-medium">{r.project_name || '-'}</div>
                    <div className="text-xs text-gray-500">{items.slice(0, 2).map((it: any) => it.service_name).join(', ')}{items.length > 2 ? ` +${items.length - 2}` : ''}</div>
                  </td>
                  <td className="font-semibold">{money(totalQuote(r))}</td>
                  <td>
                    <div className="flex flex-col gap-2">
                      <span className={statusTag(r.status || 'Novo')}>{r.status || 'Novo'}</span>
                      <select className="input !min-h-9 !py-1 text-xs" value={r.status || 'Novo'} onChange={e => updateStatus(r.id, e.target.value)}>
                        <option>Novo</option>
                        <option>Em análise</option>
                        <option>Aprovado</option>
                        <option>Recusado</option>
                        <option>Convertido</option>
                      </select>
                    </div>
                  </td>
                  <td>{brDate(String(r.created_at || '').slice(0, 10))}</td>
                  <td>
                    <div className="flex flex-wrap gap-2">
                      <button className="btn2" onClick={() => openEdit(r)}>Editar</button>
                      <button className="btn2" onClick={() => pdfQuote(r)}>PDF</button>
                      <button className="btn2" onClick={() => convertToProductionOrder(r)}>Gerar OS</button>
                      <button className="btn-danger" onClick={() => remove(r.id)}>Excluir</button>
                    </div>
                  </td>
                </tr>
              )
            })}
            {filtered.length === 0 && !loading && (
              <tr><td colSpan={7} className="py-6 text-center text-gray-500">Nenhum orçamento encontrado.</td></tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  )
}
