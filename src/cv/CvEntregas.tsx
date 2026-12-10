import { useEffect, useMemo, useState } from 'react'
import { supabase } from '../lib/supabase'

function money(v: any) {
  return Number(v || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })
}
function brNumber(v: string) {
  return Number(String(v || '').replace(/\./g, '').replace(',', '.')) || 0
}
function today() {
  return new Date().toISOString().slice(0, 10)
}
function formatDateBR(v?: string | null) {
  if (!v) return '-'
  const [y, m, d] = String(v).slice(0, 10).split('-')
  return y && m && d ? `${d}/${m}/${y}` : '-'
}
function shortTime(v?: string | null) {
  if (!v) return '-'
  return String(v).slice(0, 5)
}
async function getUserId() {
  const { data } = await supabase.auth.getUser()
  return data.user?.id || ''
}

function badgeClass(s: string) {
  if (['Concluído', 'Entregue', 'Instalado'].includes(s)) return 'tag-green'
  if (['Cancelado'].includes(s)) return 'tag-red'
  return 'tag-yellow'
}

const emptyForm = {
  id: '',
  delivery_type: 'Instalação',
  production_order_id: '',
  customer_id: '',
  team: '',
  responsible: '',
  vehicle: '',
  route: '',
  address: '',
  installation_date: today(),
  installation_time: '',
  status: 'Agendado',
  cost: '',
  notes: ''
}

export default function CvEntregas() {
  const [rows, setRows] = useState<any[]>([])
  const [orders, setOrders] = useState<any[]>([])
  const [customers, setCustomers] = useState<any[]>([])
  const [form, setForm] = useState<any>(emptyForm)
  const [editing, setEditing] = useState(false)
  const [msg, setMsg] = useState('')
  const [loading, setLoading] = useState(false)
  const [filterDate, setFilterDate] = useState('')
  const [filterStatus, setFilterStatus] = useState('Todos')
  const [search, setSearch] = useState('')

  useEffect(() => { load() }, [])

  async function load() {
    setLoading(true)
    const user_id = await getUserId()

    const instQ = supabase.from('installations').select('*').order('installation_date', { ascending: true })
    const ordQ = supabase.from('production_orders').select('id,os_number,service,customer_id,customer_name').order('created_at', { ascending: false })
    const cusQ = supabase.from('customers').select('id,name,phone,address').order('name')

    if (user_id) {
      instQ.eq('user_id', user_id)
      ordQ.eq('user_id', user_id)
      cusQ.eq('user_id', user_id)
    }

    const [i, o, c] = await Promise.all([instQ, ordQ, cusQ])

    // fallback sem user_id se necessário
    if (i.error) {
      const r = await supabase.from('installations').select('*').order('installation_date', { ascending: true })
      setRows(r.data || [])
    } else {
      setRows(i.data || [])
    }
    if (o.error) {
      const r = await supabase.from('production_orders').select('id,os_number,service,customer_id,customer_name').order('created_at', { ascending: false })
      setOrders(r.data || [])
    } else {
      setOrders((o.data || []).filter((x: any) => !x.is_deleted))
    }
    if (c.error) {
      const r = await supabase.from('customers').select('id,name,phone,address').order('name')
      setCustomers(r.data || [])
    } else {
      setCustomers(c.data || [])
    }

    setLoading(false)
  }

  function handleOrderChange(production_order_id: string) {
    const selected = orders.find(o => o.id === production_order_id)
    const cust = customers.find(c => c.id === selected?.customer_id)
    setForm((prev: any) => ({
      ...prev,
      production_order_id,
      customer_id: selected?.customer_id || prev.customer_id || '',
      address: prev.address || cust?.address || '',
      notes: prev.notes || (selected ? `${selected.os_number || 'OS'} - ${selected.service || 'Serviço'}` : '')
    }))
  }

  function handleCustomerChange(customer_id: string) {
    const cust = customers.find(c => c.id === customer_id)
    setForm((prev: any) => ({ ...prev, customer_id, address: prev.address || cust?.address || '' }))
  }

  function startEdit(row: any) {
    setEditing(true)
    setForm({
      id: row.id,
      delivery_type: row.delivery_type || 'Instalação',
      production_order_id: row.production_order_id || row.service_order_id || '',
      customer_id: row.customer_id || '',
      team: row.team || '',
      responsible: row.responsible || '',
      vehicle: row.vehicle || '',
      route: row.route || '',
      address: row.address || '',
      installation_date: row.installation_date || today(),
      installation_time: row.installation_time ? shortTime(row.installation_time) : '',
      status: row.status || 'Agendado',
      cost: String(row.cost ?? ''),
      notes: row.notes || ''
    })
    window.scrollTo({ top: 0, behavior: 'smooth' })
  }

  function cancelEdit() {
    setEditing(false)
    setForm(emptyForm)
    setMsg('')
  }

  async function save(e: React.FormEvent) {
    e.preventDefault()
    setMsg('')
    const user_id = await getUserId()
    const payload: any = {
      delivery_type: form.delivery_type,
      production_order_id: form.production_order_id || null,
      service_order_id: form.production_order_id || null, // compat
      customer_id: form.customer_id || null,
      client_id: form.customer_id || null, // compat
      team: form.team || null,
      responsible: form.responsible || null,
      vehicle: form.vehicle || null,
      route: form.route || null,
      address: form.address || null,
      installation_date: form.installation_date || today(),
      installation_time: form.installation_time || null,
      status: form.status || 'Agendado',
      cost: brNumber(form.cost),
      notes: form.notes || null
    }
    if (user_id) payload.user_id = user_id
    if (['Concluído', 'Entregue', 'Instalado'].includes(payload.status)) payload.completed_at = new Date().toISOString()

    const res = editing
      ? await supabase.from('installations').update(payload).eq('id', form.id)
      : await supabase.from('installations').insert(payload)

    if (res.error) { setMsg('Erro ao salvar: ' + res.error.message); return }
    setMsg(editing ? 'Agendamento atualizado.' : 'Agendamento criado.')
    setEditing(false)
    setForm(emptyForm)
    load()
  }

  async function updateStatus(id: string, status: string) {
    const payload: any = { status }
    if (['Concluído', 'Entregue', 'Instalado'].includes(status)) payload.completed_at = new Date().toISOString()
    await supabase.from('installations').update(payload).eq('id', id)
    load()
  }

  async function remove(id: string) {
    if (!confirm('Apagar este agendamento?')) return
    await supabase.from('installations').delete().eq('id', id)
    load()
  }

  const filtered = useMemo(() => {
    const q = search.toLowerCase().trim()
    return rows.filter(r => {
      if (filterDate && r.installation_date !== filterDate) return false
      if (filterStatus !== 'Todos' && r.status !== filterStatus) return false
      if (q) {
        const cust = customers.find(c => c.id === r.customer_id)
        const ord = orders.find(o => o.id === (r.production_order_id || r.service_order_id))
        const blob = [r.delivery_type, r.team, r.responsible, r.vehicle, r.route, r.address, r.notes, r.status, cust?.name, ord?.os_number, ord?.service].join(' ').toLowerCase()
        if (!blob.includes(q)) return false
      }
      return true
    })
  }, [rows, filterDate, filterStatus, search, customers, orders])

  const stats = useMemo(() => {
    const todayStr = today()
    const todayRows = rows.filter(r => r.installation_date === todayStr)
    const pending = rows.filter(r => !['Concluído', 'Entregue', 'Instalado', 'Cancelado'].includes(r.status))
    const delayed = pending.filter(r => r.installation_date && r.installation_date < todayStr)
    return { today: todayRows.length, pending: pending.length, delayed: delayed.length, total: rows.length }
  }, [rows])

  function customerName(id: string) {
    return customers.find(c => c.id === id)?.name || '-'
  }
  function orderLabel(id: string) {
    const o = orders.find(x => x.id === id)
    return o ? `${o.os_number || 'OS'} - ${o.service || ''}` : '-'
  }

  return (
    <div className="space-y-4">
      <div className="grid gap-3 sm:grid-cols-4">
        <div className="card"><p className="text-sm text-gray-500">Hoje</p><p className="mt-1 text-2xl font-black">{stats.today}</p></div>
        <div className="card"><p className="text-sm text-gray-500">Pendentes</p><p className="mt-1 text-2xl font-black">{stats.pending}</p></div>
        <div className="card"><p className="text-sm text-gray-500">Atrasados</p><p className="mt-1 text-2xl font-black text-red-600">{stats.delayed}</p></div>
        <div className="card"><p className="text-sm text-gray-500">Total</p><p className="mt-1 text-2xl font-black">{stats.total}</p></div>
      </div>

      <div className="panel">
        <div className="mb-4 flex flex-col gap-3 md:flex-row md:items-end md:justify-between">
          <div>
            <h3 className="mb-1">Entregas / Instalação (Comunicação Visual)</h3>
            <p className="text-sm text-gray-500">Agenda de instalação, entrega, retirada, medição e visita técnica.</p>
          </div>
          <div className="flex flex-col gap-2 sm:flex-row">
            <input className="input" type="date" value={filterDate} onChange={e => setFilterDate(e.target.value)} />
            <select className="input" value={filterStatus} onChange={e => setFilterStatus(e.target.value)}>
              <option>Todos</option>
              <option>Agendado</option>
              <option>Em rota</option>
              <option>Em execução</option>
              <option>Reagendado</option>
              <option>Concluído</option>
              <option>Entregue</option>
              <option>Instalado</option>
              <option>Cancelado</option>
            </select>
            {(filterDate || filterStatus !== 'Todos') && <button className="btn2" type="button" onClick={() => { setFilterDate(''); setFilterStatus('Todos') }}>Limpar</button>}
          </div>
        </div>

        {msg && <p className="mb-3 rounded-xl bg-yellow-50 p-3 text-sm text-yellow-800">{msg}</p>}

        <form onSubmit={save} className="grid gap-3 md:grid-cols-4">
          <div>
            <label className="label">Tipo</label>
            <select className="input" value={form.delivery_type} onChange={e => setForm({ ...form, delivery_type: e.target.value })}>
              <option>Instalação</option>
              <option>Entrega</option>
              <option>Retirada</option>
              <option>Medição</option>
              <option>Visita técnica</option>
            </select>
          </div>
          <div>
            <label className="label">OS Produção (opcional)</label>
            <select className="input" value={form.production_order_id} onChange={e => handleOrderChange(e.target.value)}>
              <option value="">Sem OS vinculada</option>
              {orders.map(o => <option key={o.id} value={o.id}>{o.os_number || 'OS'} - {o.service || 'Serviço'}</option>)}
            </select>
          </div>
          <div>
            <label className="label">Cliente</label>
            <select className="input" value={form.customer_id} onChange={e => handleCustomerChange(e.target.value)}>
              <option value="">Selecione</option>
              {customers.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
            </select>
          </div>
          <div>
            <label className="label">Status</label>
            <select className="input" value={form.status} onChange={e => setForm({ ...form, status: e.target.value })}>
              <option>Agendado</option>
              <option>Em rota</option>
              <option>Em execução</option>
              <option>Reagendado</option>
              <option>Concluído</option>
              <option>Entregue</option>
              <option>Instalado</option>
              <option>Cancelado</option>
            </select>
          </div>

          <div>
            <label className="label">Data</label>
            <input className="input" type="date" value={form.installation_date} onChange={e => setForm({ ...form, installation_date: e.target.value })} />
          </div>
          <div>
            <label className="label">Hora</label>
            <input className="input" type="time" value={form.installation_time} onChange={e => setForm({ ...form, installation_time: e.target.value })} />
          </div>
          <div>
            <label className="label">Responsável</label>
            <input className="input" placeholder="Nome" value={form.responsible} onChange={e => setForm({ ...form, responsible: e.target.value })} />
          </div>
          <div>
            <label className="label">Equipe</label>
            <input className="input" placeholder="Equipe" value={form.team} onChange={e => setForm({ ...form, team: e.target.value })} />
          </div>

          <div>
            <label className="label">Veículo</label>
            <input className="input" placeholder="Ex: Fiorino" value={form.vehicle} onChange={e => setForm({ ...form, vehicle: e.target.value })} />
          </div>
          <div>
            <label className="label">Rota / Região</label>
            <input className="input" placeholder="Bairro / cidade" value={form.route} onChange={e => setForm({ ...form, route: e.target.value })} />
          </div>
          <div>
            <label className="label">Custo (R$)</label>
            <input className="input" placeholder="0,00" value={form.cost} onChange={e => setForm({ ...form, cost: e.target.value })} />
          </div>
          <div>
            <label className="label">Endereço</label>
            <input className="input" placeholder="Endereço completo" value={form.address} onChange={e => setForm({ ...form, address: e.target.value })} />
          </div>

          <div className="md:col-span-4">
            <label className="label">Observações</label>
            <textarea className="input" rows={3} placeholder="Detalhes, ponto de referência, materiais..." value={form.notes} onChange={e => setForm({ ...form, notes: e.target.value })} />
          </div>

          <div className="md:col-span-4 flex flex-wrap gap-2">
            <button className="btn" type="submit">{editing ? 'Salvar alteração' : 'Adicionar agendamento'}</button>
            {editing && <button type="button" className="btn2" onClick={cancelEdit}>Cancelar</button>}
          </div>
        </form>
      </div>

      <div className="panel overflow-x-auto">
        <div className="mb-3 flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
          <h3 className="mb-0">Agenda</h3>
          <input className="input sm:max-w-xs" placeholder="Buscar..." value={search} onChange={e => setSearch(e.target.value)} />
        </div>
        <table className="w-full min-w-[980px] text-sm">
          <thead>
            <tr>
              <th>Data/Hora</th>
              <th>Tipo</th>
              <th>Cliente</th>
              <th>OS</th>
              <th>Endereço</th>
              <th>Responsável</th>
              <th>Status</th>
              <th>Custo</th>
              <th>Ações</th>
            </tr>
          </thead>
          <tbody>
            {filtered.map(r => (
              <tr key={r.id}>
                <td>
                  <div className="font-semibold">{formatDateBR(r.installation_date)}</div>
                  <div className="text-xs text-gray-500">{shortTime(r.installation_time)}</div>
                </td>
                <td>{r.delivery_type || '-'}</td>
                <td>{customerName(r.customer_id) || '-'}</td>
                <td>{orderLabel(r.production_order_id || r.service_order_id)}</td>
                <td className="max-w-[220px] truncate" title={r.address || ''}>{r.address || '-'}</td>
                <td>
                  <div>{r.responsible || '-'}</div>
                  {r.team && <div className="text-xs text-gray-500">Equipe: {r.team}</div>}
                </td>
                <td>
                  <div className="flex flex-col gap-2">
                    <span className={badgeClass(r.status)}>{r.status || 'Agendado'}</span>
                    <select className="input !min-h-9 !py-1 text-xs" value={r.status || 'Agendado'} onChange={e => updateStatus(r.id, e.target.value)}>
                      <option>Agendado</option>
                      <option>Em rota</option>
                      <option>Em execução</option>
                      <option>Reagendado</option>
                      <option>Concluído</option>
                      <option>Entregue</option>
                      <option>Instalado</option>
                      <option>Cancelado</option>
                    </select>
                  </div>
                </td>
                <td>{money(r.cost)}</td>
                <td>
                  <div className="flex flex-wrap gap-2">
                    <button className="btn2" onClick={() => startEdit(r)}>Editar</button>
                    <button className="btn-danger" onClick={() => remove(r.id)}>Apagar</button>
                  </div>
                </td>
              </tr>
            ))}
            {filtered.length === 0 && !loading && (
              <tr><td colSpan={9} className="py-6 text-center text-gray-500">Nenhum agendamento.</td></tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  )
}
