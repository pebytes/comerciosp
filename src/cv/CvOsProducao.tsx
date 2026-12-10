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

const statuses = ['Entrada', 'Designer', 'Produção', 'Impressão', 'Acabamento', 'Pronto', 'Entregue', 'Cancelado']
const priorities = ['Baixa', 'Média', 'Alta', 'Urgente']

function statusTag(s: string) {
  if (['Pronto', 'Entregue'].includes(s)) return 'tag-green'
  if (['Cancelado', 'Urgente'].includes(s)) return 'tag-red'
  return 'tag-yellow'
}
function priorityTag(p: string) {
  if (p === 'Urgente') return 'tag-red'
  if (p === 'Alta') return 'tag-yellow'
  return 'tag-green'
}

async function nextOsNumber() {
  const { data } = await supabase.from('production_orders').select('os_number').order('created_at', { ascending: false }).limit(50)
  let max = 0
  for (const r of data || []) {
    const m = String(r.os_number || '').match(/(\d+)/)
    if (m) max = Math.max(max, Number(m[1]))
  }
  return `CV-${String(max + 1).padStart(4, '0')}`
}

const emptyForm = {
  id: '',
  os_number: '',
  customer_id: '',
  customer_name: '',
  phone: '',
  service: '',
  service_type: '',
  finishing: '',
  measures: '',
  description: '',
  estimated_price: '',
  priority: 'Média',
  status: 'Entrada',
  due_date: '',
  delivered_at: '',
  designer_responsible: '',
  printer_responsible: ''
}

export default function CvOsProducao() {
  const [rows, setRows] = useState<any[]>([])
  const [customers, setCustomers] = useState<any[]>([])
  const [loading, setLoading] = useState(false)
  const [msg, setMsg] = useState('')
  const [showForm, setShowForm] = useState(false)
  const [form, setForm] = useState<any>(emptyForm)
  const [search, setSearch] = useState('')
  const [statusFilter, setStatusFilter] = useState('')
  const [priorityFilter, setPriorityFilter] = useState('')

  useEffect(() => { load() }, [])

  async function load() {
    setLoading(true)
    setMsg('')
    const user_id = await getUserId()
    let q = supabase.from('production_orders').select('*').order('created_at', { ascending: false })
    let c = supabase.from('customers').select('id,name,phone,address').order('name')
    if (user_id) { q = q.eq('user_id', user_id); c = c.eq('user_id', user_id) }
    const [or, cr] = await Promise.all([q, c])
    if (or.error) {
      const r2 = await supabase.from('production_orders').select('*').order('created_at', { ascending: false })
      setRows((r2.data || []).filter((r: any) => !r.is_deleted))
    } else {
      setRows((or.data || []).filter((r: any) => !r.is_deleted))
    }
    if (cr.error) {
      const r2 = await supabase.from('customers').select('id,name,phone,address').order('name')
      setCustomers(r2.data || [])
    } else {
      setCustomers(cr.data || [])
    }
    setLoading(false)
  }

  const filtered = useMemo(() => {
    const q = search.toLowerCase().trim()
    return rows.filter(r => {
      const blob = [r.os_number, r.customer_name, r.service, r.service_type, r.description, r.finishing, r.measures, r.status, r.priority].join(' ').toLowerCase()
      if (q && !blob.includes(q)) return false
      if (statusFilter && r.status !== statusFilter) return false
      if (priorityFilter && r.priority !== priorityFilter) return false
      return true
    })
  }, [rows, search, statusFilter, priorityFilter])

  async function openNew() {
    const os_number = await nextOsNumber()
    setForm({ ...emptyForm, os_number })
    setShowForm(true)
    setMsg('')
    window.scrollTo({ top: 0, behavior: 'smooth' })
  }

  function openEdit(r: any) {
    setForm({
      id: r.id,
      os_number: r.os_number || '',
      customer_id: r.customer_id || '',
      customer_name: r.customer_name || '',
      phone: r.phone || '',
      service: r.service || '',
      service_type: r.service_type || '',
      finishing: r.finishing || '',
      measures: r.measures || '',
      description: r.description || '',
      estimated_price: String(r.estimated_price ?? ''),
      priority: r.priority || 'Média',
      status: r.status || 'Entrada',
      due_date: r.due_date || '',
      delivered_at: r.delivered_at || '',
      designer_responsible: r.designer_responsible || '',
      printer_responsible: r.printer_responsible || ''
    })
    setShowForm(true)
    setMsg('Editando OS de produção.')
    window.scrollTo({ top: 0, behavior: 'smooth' })
  }

  function onSelectCustomer(customerId: string) {
    const c = customers.find(x => x.id === customerId)
    setForm((prev: any) => ({
      ...prev,
      customer_id: customerId,
      customer_name: c?.name || prev.customer_name,
      phone: c?.phone || prev.phone
    }))
  }

  async function save(e: React.FormEvent) {
    e.preventDefault()
    setMsg('')
    const user_id = await getUserId()
    const payload: any = {
      os_number: form.os_number || await nextOsNumber(),
      customer_id: form.customer_id || null,
      customer_name: form.customer_name || null,
      phone: form.phone || null,
      service: form.service || null,
      service_type: form.service_type || null,
      finishing: form.finishing || null,
      measures: form.measures || null,
      description: form.description || null,
      estimated_price: brNumber(form.estimated_price),
      priority: form.priority || 'Média',
      status: form.status || 'Entrada',
      due_date: form.due_date || null,
      delivered_at: form.delivered_at || null,
      designer_responsible: form.designer_responsible || null,
      printer_responsible: form.printer_responsible || null
    }
    if (payload.status === 'Entregue' && !payload.delivered_at) payload.delivered_at = today()
    if (user_id) payload.user_id = user_id

    const res = form.id
      ? await supabase.from('production_orders').update(payload).eq('id', form.id)
      : await supabase.from('production_orders').insert(payload)

    if (res.error) { setMsg('Erro ao salvar OS: ' + res.error.message); return }
    setMsg(form.id ? 'OS de produção atualizada.' : 'OS de produção criada.')
    setShowForm(false)
    setForm(emptyForm)
    load()
  }

  async function patch(id: string, field: string, value: any) {
    const update: any = { [field]: value }
    if (field === 'status' && value === 'Entregue') update.delivered_at = today()
    await supabase.from('production_orders').update(update).eq('id', id)
    load()
  }

  async function remove(r: any) {
    if (!confirm(`Excluir a OS ${r.os_number || ''}?`)) return
    // soft delete se coluna existir; fallback hard delete
    const soft = await supabase.from('production_orders').update({ is_deleted: true, deleted_at: new Date().toISOString() }).eq('id', r.id)
    if (soft.error) {
      await supabase.from('production_orders').delete().eq('id', r.id)
    }
    load()
  }

  function pdfOs(r: any) {
    const doc = new jsPDF()
    const pageW = doc.internal.pageSize.getWidth()
    const margin = 14
    const contentW = pageW - margin * 2

    doc.setFillColor(250, 204, 21)
    doc.rect(0, 0, pageW, 30, 'F')
    doc.setTextColor(17, 24, 39)
    doc.setFont('helvetica', 'bold')
    doc.setFontSize(18)
    doc.text('OS DE PRODUÇÃO - COMUNICAÇÃO VISUAL', margin, 18)

    doc.setFontSize(10)
    doc.setFont('helvetica', 'normal')
    doc.text(`Nº: ${r.os_number || '-'}`, margin, 42)
    doc.text(`Emissão: ${brDate(String(r.created_at || '').slice(0, 10))}`, margin, 48)
    doc.text(`Entrega prevista: ${brDate(r.due_date)}`, margin, 54)
    doc.text(`Status: ${r.status || '-'}`, pageW - margin, 42, { align: 'right' })
    doc.text(`Prioridade: ${r.priority || '-'}`, pageW - margin, 48, { align: 'right' })

    doc.setDrawColor(220, 220, 220)
    doc.line(margin, 60, pageW - margin, 60)

    doc.setFont('helvetica', 'bold')
    doc.text('Cliente', margin, 70)
    doc.setFont('helvetica', 'normal')
    doc.text(`${r.customer_name || '-'}`, margin, 76)
    doc.text(`Telefone: ${r.phone || '-'}`, margin, 82)

    doc.setFont('helvetica', 'bold')
    doc.text('Serviço / Produção', margin, 96)
    doc.setFont('helvetica', 'normal')
    const svc = doc.splitTextToSize(`${r.service || '-'}${r.service_type ? ` (${r.service_type})` : ''}`, contentW)
    doc.text(svc, margin, 102)
    let y = 102 + svc.length * 5

    const fields: [string, string][] = [
      ['Medidas', r.measures || '-'],
      ['Acabamento', r.finishing || '-'],
      ['Designer', r.designer_responsible || '-'],
      ['Impressor/Produção', r.printer_responsible || '-'],
      ['Valor estimado', money(r.estimated_price)]
    ]
    fields.forEach(([k, v]) => {
      if (y > 270) { doc.addPage(); y = 20 }
      doc.setFont('helvetica', 'bold')
      doc.text(`${k}:`, margin, y)
      doc.setFont('helvetica', 'normal')
      doc.text(String(v), margin + 45, y)
      y += 7
    })

    if (r.description) {
      y += 2
      if (y > 260) { doc.addPage(); y = 20 }
      doc.setFont('helvetica', 'bold')
      doc.text('Descrição / Observações:', margin, y)
      y += 6
      doc.setFont('helvetica', 'normal')
      const desc = doc.splitTextToSize(String(r.description), contentW)
      doc.text(desc, margin, y)
      y += desc.length * 5 + 4
    }

    // itens do orçamento (se houver)
    const items = Array.isArray(r.quote_items) ? r.quote_items : []
    if (items.length > 0) {
      if (y > 250) { doc.addPage(); y = 20 }
      y += 4
      doc.setFont('helvetica', 'bold')
      doc.text('Itens', margin, y)
      y += 6
      doc.setFont('helvetica', 'normal')
      doc.setFontSize(9)
      items.forEach((item: any, idx: number) => {
        if (y > 275) { doc.addPage(); y = 20 }
        const line = `${idx + 1}. ${item.service_name || 'Serviço'} — Qtd: ${item.quantity || 1} — ${money(item.estimated_price)}`
        const lines = doc.splitTextToSize(line, contentW)
        doc.text(lines, margin, y)
        y += lines.length * 5 + 2
      })
      doc.setFontSize(10)
    }

    // assinaturas
    if (y > 240) { doc.addPage(); y = 20 }
    y = Math.max(y + 20, 240)
    doc.setDrawColor(100, 100, 100)
    doc.line(margin, y, margin + 80, y)
    doc.line(pageW - margin - 80, y, pageW - margin, y)
    doc.setFontSize(9)
    doc.text('Responsável', margin, y + 5)
    doc.text('Cliente', pageW - margin - 80, y + 5)

    doc.save(`os-producao-${r.os_number || 'cv'}.pdf`)
  }

  const totalFiltered = filtered.reduce((s, r) => s + Number(r.estimated_price || 0), 0)

  return (
    <div className="space-y-4">
      <div className="grid gap-3 sm:grid-cols-4">
        <div className="card"><p className="text-sm text-gray-500">OS (filtro)</p><p className="mt-1 text-2xl font-black">{filtered.length}</p></div>
        <div className="card"><p className="text-sm text-gray-500">Em produção</p><p className="mt-1 text-2xl font-black">{filtered.filter(r => ['Designer','Produção','Impressão','Acabamento'].includes(r.status)).length}</p></div>
        <div className="card"><p className="text-sm text-gray-500">Prontas / Entregues</p><p className="mt-1 text-2xl font-black">{filtered.filter(r => ['Pronto','Entregue'].includes(r.status)).length}</p></div>
        <div className="card"><p className="text-sm text-gray-500">Valor total</p><p className="mt-1 text-2xl font-black">{money(totalFiltered)}</p></div>
      </div>

      <div className="panel">
        <div className="mb-4 flex flex-col gap-3 md:flex-row md:items-end md:justify-between">
          <div>
            <h3 className="mb-1">OS Produção (Comunicação Visual)</h3>
            <p className="text-sm text-gray-500">Ordens de serviço para produção gráfica: lona, adesivo, fachada, banner, etc.</p>
          </div>
          <div className="flex flex-wrap gap-2">
            <button className="btn2" onClick={load}>{loading ? 'Atualizando...' : 'Atualizar'}</button>
            <button className="btn" onClick={openNew}>+ Nova OS</button>
          </div>
        </div>

        {msg && <p className="mb-3 rounded-xl bg-yellow-50 p-3 text-sm text-yellow-800">{msg}</p>}

        <div className="grid gap-3 md:grid-cols-4">
          <div className="md:col-span-2">
            <label className="label">Buscar</label>
            <input className="input" placeholder="Nº, cliente, serviço..." value={search} onChange={e => setSearch(e.target.value)} />
          </div>
          <div>
            <label className="label">Status</label>
            <select className="input" value={statusFilter} onChange={e => setStatusFilter(e.target.value)}>
              <option value="">Todos</option>
              {statuses.map(s => <option key={s} value={s}>{s}</option>)}
            </select>
          </div>
          <div>
            <label className="label">Prioridade</label>
            <select className="input" value={priorityFilter} onChange={e => setPriorityFilter(e.target.value)}>
              <option value="">Todas</option>
              {priorities.map(p => <option key={p} value={p}>{p}</option>)}
            </select>
          </div>
        </div>
      </div>

      {showForm && (
        <div className="panel">
          <div className="mb-4 flex items-center justify-between gap-3">
            <h3 className="mb-0">{form.id ? `Editar ${form.os_number}` : 'Nova OS de Produção'}</h3>
            <button className="btn2" type="button" onClick={() => { setShowForm(false); setForm(emptyForm) }}>Fechar</button>
          </div>

          <form onSubmit={save} className="grid gap-3 md:grid-cols-4">
            <div>
              <label className="label">Nº OS</label>
              <input className="input" value={form.os_number} onChange={e => setForm({ ...form, os_number: e.target.value })} />
            </div>
            <div>
              <label className="label">Cliente (cadastro)</label>
              <select className="input" value={form.customer_id} onChange={e => onSelectCustomer(e.target.value)}>
                <option value="">Selecionar...</option>
                {customers.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
              </select>
            </div>
            <div>
              <label className="label">Nome do cliente</label>
              <input className="input" value={form.customer_name} onChange={e => setForm({ ...form, customer_name: e.target.value })} placeholder="Nome" />
            </div>
            <div>
              <label className="label">Telefone</label>
              <input className="input" value={form.phone} onChange={e => setForm({ ...form, phone: e.target.value })} />
            </div>

            <div className="md:col-span-2">
              <label className="label">Serviço</label>
              <input className="input" placeholder="Ex: Fachada em ACM, Banner, Adesivo de vitrine..." value={form.service} onChange={e => setForm({ ...form, service: e.target.value })} required />
            </div>
            <div>
              <label className="label">Tipo / Categoria</label>
              <input className="input" placeholder="Ex: Fachada, Impressão, Adesivo..." value={form.service_type} onChange={e => setForm({ ...form, service_type: e.target.value })} />
            </div>
            <div>
              <label className="label">Acabamento</label>
              <input className="input" placeholder="Ex: Bastão e ilhós, laminação..." value={form.finishing} onChange={e => setForm({ ...form, finishing: e.target.value })} />
            </div>

            <div>
              <label className="label">Medidas</label>
              <input className="input" placeholder="Ex: 300x200cm" value={form.measures} onChange={e => setForm({ ...form, measures: e.target.value })} />
            </div>
            <div>
              <label className="label">Valor estimado (R$)</label>
              <input className="input" value={form.estimated_price} onChange={e => setForm({ ...form, estimated_price: e.target.value })} />
            </div>
            <div>
              <label className="label">Prioridade</label>
              <select className="input" value={form.priority} onChange={e => setForm({ ...form, priority: e.target.value })}>
                {priorities.map(p => <option key={p} value={p}>{p}</option>)}
              </select>
            </div>
            <div>
              <label className="label">Status</label>
              <select className="input" value={form.status} onChange={e => setForm({ ...form, status: e.target.value })}>
                {statuses.map(s => <option key={s} value={s}>{s}</option>)}
              </select>
            </div>

            <div>
              <label className="label">Entrega prevista</label>
              <input className="input" type="date" value={form.due_date} onChange={e => setForm({ ...form, due_date: e.target.value })} />
            </div>
            <div>
              <label className="label">Data entrega real</label>
              <input className="input" type="date" value={form.delivered_at} onChange={e => setForm({ ...form, delivered_at: e.target.value })} />
            </div>
            <div>
              <label className="label">Designer responsável</label>
              <input className="input" value={form.designer_responsible} onChange={e => setForm({ ...form, designer_responsible: e.target.value })} />
            </div>
            <div>
              <label className="label">Impressor / Produção</label>
              <input className="input" value={form.printer_responsible} onChange={e => setForm({ ...form, printer_responsible: e.target.value })} />
            </div>

            <div className="md:col-span-4">
              <label className="label">Descrição / Observações</label>
              <textarea className="input" rows={4} value={form.description} onChange={e => setForm({ ...form, description: e.target.value })} placeholder="Detalhes do trabalho, cores, material, observações..." />
            </div>

            <div className="md:col-span-4 flex flex-wrap gap-2">
              <button className="btn" type="submit">{form.id ? 'Salvar alterações' : 'Criar OS de Produção'}</button>
              <button type="button" className="btn2" onClick={() => { setShowForm(false); setForm(emptyForm) }}>Cancelar</button>
            </div>
          </form>
        </div>
      )}

      <div className="panel overflow-x-auto">
        <table className="w-full min-w-[1100px] text-sm">
          <thead>
            <tr>
              <th>Nº</th>
              <th>Cliente</th>
              <th>Serviço</th>
              <th>Prazo</th>
              <th>Prioridade</th>
              <th>Status</th>
              <th>Valor</th>
              <th>Ações</th>
            </tr>
          </thead>
          <tbody>
            {filtered.map(r => (
              <tr key={r.id}>
                <td className="font-bold">{r.os_number || '-'}</td>
                <td>
                  <div className="font-semibold">{r.customer_name || '-'}</div>
                  <div className="text-xs text-gray-500">{r.phone || ''}</div>
                </td>
                <td>
                  <div className="font-medium">{r.service || '-'}</div>
                  <div className="text-xs text-gray-500">{[r.measures, r.finishing].filter(Boolean).join(' • ')}</div>
                </td>
                <td>
                  <div>{brDate(r.due_date)}</div>
                  {r.delivered_at && <div className="text-xs text-green-700">Entregue: {brDate(r.delivered_at)}</div>}
                </td>
                <td>
                  <div className="flex flex-col gap-2">
                    <span className={priorityTag(r.priority || 'Média')}>{r.priority || 'Média'}</span>
                    <select className="input !min-h-9 !py-1 text-xs" value={r.priority || 'Média'} onChange={e => patch(r.id, 'priority', e.target.value)}>
                      {priorities.map(p => <option key={p} value={p}>{p}</option>)}
                    </select>
                  </div>
                </td>
                <td>
                  <div className="flex flex-col gap-2">
                    <span className={statusTag(r.status || 'Entrada')}>{r.status || 'Entrada'}</span>
                    <select className="input !min-h-9 !py-1 text-xs" value={r.status || 'Entrada'} onChange={e => patch(r.id, 'status', e.target.value)}>
                      {statuses.map(s => <option key={s} value={s}>{s}</option>)}
                    </select>
                  </div>
                </td>
                <td className="font-semibold">{money(r.estimated_price)}</td>
                <td>
                  <div className="flex flex-wrap gap-2">
                    <button className="btn2" onClick={() => openEdit(r)}>Editar</button>
                    <button className="btn2" onClick={() => pdfOs(r)}>PDF</button>
                    <button className="btn-danger" onClick={() => remove(r)}>Excluir</button>
                  </div>
                </td>
              </tr>
            ))}
            {filtered.length === 0 && !loading && (
              <tr><td colSpan={8} className="py-6 text-center text-gray-500">Nenhuma OS de produção encontrada.</td></tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  )
}
