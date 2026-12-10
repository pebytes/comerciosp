import { useEffect, useState } from 'react'
import { supabase } from '../lib/supabase'

function money(v: any) {
  return Number(v || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })
}
function brNumber(v: string) {
  return Number(String(v || '').replace(/\./g, '').replace(',', '.')) || 0
}
async function getUserId() {
  const { data } = await supabase.auth.getUser()
  return data.user?.id || ''
}

const emptyForm = { material: '', quantity: '', unit: 'm²', min_quantity: '', unit_cost: '', notes: '' }

export default function CvMateriais() {
  const [rows, setRows] = useState<any[]>([])
  const [form, setForm] = useState(emptyForm)
  const [msg, setMsg] = useState('')
  const [loading, setLoading] = useState(false)
  const [search, setSearch] = useState('')

  useEffect(() => { load() }, [])

  async function load() {
    setLoading(true)
    const user_id = await getUserId()
    let query = supabase.from('inventory').select('*').order('material')
    if (user_id) query = query.eq('user_id', user_id)
    const { data, error } = await query
    if (error) {
      const r2 = await supabase.from('inventory').select('*').order('material')
      setRows(r2.data || [])
    } else {
      setRows(data || [])
    }
    setLoading(false)
  }

  async function save(e: React.FormEvent) {
    e.preventDefault()
    setMsg('')
    const user_id = await getUserId()
    const qty = brNumber(form.quantity)
    const unitCost = brNumber(form.unit_cost)
    const payload: any = {
      material: form.material,
      quantity: qty,
      unit: form.unit || 'un',
      min_quantity: brNumber(form.min_quantity),
      unit_cost: unitCost,
      total_cost: qty * unitCost,
      notes: form.notes || null
    }
    if (user_id) payload.user_id = user_id

    const { error } = await supabase.from('inventory').insert(payload)
    if (error) { setMsg('Erro ao salvar: ' + error.message); return }
    setMsg('Material cadastrado.')
    setForm(emptyForm)
    load()
  }

  async function updateQty(id: string, quantity: string, unitCost: string) {
    const q = brNumber(quantity)
    const c = brNumber(unitCost)
    await supabase.from('inventory').update({ quantity: q, unit_cost: c, total_cost: q * c }).eq('id', id)
    load()
  }

  async function remove(id: string) {
    if (!confirm('Apagar este material?')) return
    await supabase.from('inventory').delete().eq('id', id)
    load()
  }

  const filtered = rows.filter(r => {
    const q = search.toLowerCase().trim()
    if (!q) return true
    return [r.material, r.notes, r.unit].join(' ').toLowerCase().includes(q)
  })

  const totalValor = rows.reduce((acc, r) => acc + Number(r.total_cost || Number(r.quantity || 0) * Number(r.unit_cost || 0) || 0), 0)
  const baixos = rows.filter(r => Number(r.quantity) <= Number(r.min_quantity || 0)).length

  return (
    <div className="space-y-4">
      <div className="grid gap-3 sm:grid-cols-3">
        <div className="card">
          <p className="text-sm text-gray-500">Materiais</p>
          <p className="mt-1 text-2xl font-black">{rows.length}</p>
        </div>
        <div className="card">
          <p className="text-sm text-gray-500">Estoque baixo</p>
          <p className="mt-1 text-2xl font-black text-red-600">{baixos}</p>
        </div>
        <div className="card">
          <p className="text-sm text-gray-500">Valor total em estoque</p>
          <p className="mt-1 text-2xl font-black">{money(totalValor)}</p>
        </div>
      </div>

      <div className="panel">
        <h3>Materiais / Estoque (Comunicação Visual)</h3>
        <p className="mb-4 text-sm text-gray-500">Controle de materiais de produção: lona, adesivo, ACM, tinta, chapa, etc.</p>
        {msg && <p className="mb-3 rounded-xl bg-yellow-50 p-3 text-sm text-yellow-800">{msg}</p>}

        <form onSubmit={save} className="grid gap-3 md:grid-cols-6">
          <div className="md:col-span-2">
            <label className="label">Material</label>
            <input className="input" placeholder="Ex: Lona 440g, Adesivo vinil..." value={form.material} onChange={e => setForm({ ...form, material: e.target.value })} required />
          </div>
          <div>
            <label className="label">Quantidade</label>
            <input className="input" placeholder="0" value={form.quantity} onChange={e => setForm({ ...form, quantity: e.target.value })} required />
          </div>
          <div>
            <label className="label">Unidade</label>
            <input className="input" placeholder="m², un, rolo..." value={form.unit} onChange={e => setForm({ ...form, unit: e.target.value })} />
          </div>
          <div>
            <label className="label">Estoque mínimo</label>
            <input className="input" placeholder="0" value={form.min_quantity} onChange={e => setForm({ ...form, min_quantity: e.target.value })} />
          </div>
          <div>
            <label className="label">Valor unitário (R$)</label>
            <input className="input" placeholder="0,00" value={form.unit_cost} onChange={e => setForm({ ...form, unit_cost: e.target.value })} />
          </div>
          <div className="md:col-span-5">
            <label className="label">Observações</label>
            <input className="input" placeholder="Fornecedor, cor, medidas..." value={form.notes} onChange={e => setForm({ ...form, notes: e.target.value })} />
          </div>
          <div className="flex items-end">
            <button className="btn w-full" type="submit">Adicionar</button>
          </div>
        </form>
      </div>

      <div className="panel overflow-x-auto">
        <div className="mb-3 flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
          <h3 className="mb-0">Lista de materiais</h3>
          <input className="input sm:max-w-xs" placeholder="Buscar material..." value={search} onChange={e => setSearch(e.target.value)} />
        </div>
        <table className="w-full min-w-[860px] text-sm">
          <thead>
            <tr>
              <th>Material</th>
              <th>Qtd</th>
              <th>Unidade</th>
              <th>Mínimo</th>
              <th>Valor unit.</th>
              <th>Total</th>
              <th>Status</th>
              <th>Ações</th>
            </tr>
          </thead>
          <tbody>
            {filtered.map(r => {
              const low = Number(r.quantity) <= Number(r.min_quantity || 0)
              return (
                <tr key={r.id}>
                  <td>
                    <div className="font-semibold">{r.material}</div>
                    {r.notes && <div className="text-xs text-gray-500">{r.notes}</div>}
                  </td>
                  <td>
                    <input className="input max-w-[110px]" defaultValue={r.quantity} onBlur={e => updateQty(r.id, e.target.value, String(r.unit_cost ?? 0))} />
                  </td>
                  <td>{r.unit}</td>
                  <td>{r.min_quantity}</td>
                  <td>
                    <input className="input max-w-[120px]" defaultValue={r.unit_cost ?? 0} onBlur={e => updateQty(r.id, String(r.quantity ?? 0), e.target.value)} />
                  </td>
                  <td className="font-semibold">{money(Number(r.total_cost || Number(r.quantity || 0) * Number(r.unit_cost || 0) || 0))}</td>
                  <td>
                    <span className={low ? 'tag-red' : 'tag-green'}>{low ? 'Baixo' : 'OK'}</span>
                  </td>
                  <td>
                    <button className="btn-danger" onClick={() => remove(r.id)}>Apagar</button>
                  </td>
                </tr>
              )
            })}
            {filtered.length === 0 && !loading && (
              <tr><td colSpan={8} className="py-6 text-center text-gray-500">Nenhum material cadastrado.</td></tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  )
}
