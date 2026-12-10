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

const pricingTypes = [
  { value: 'm2', label: 'Por m²', unit: 'm²' },
  { value: 'quantity', label: 'Por quantidade', unit: 'un' }
]

function unitLabel(type?: string) {
  return type === 'quantity' ? 'un' : 'm²'
}

const emptyForm = { name: '', pricing_type: 'm2', price_m2_partner: '', price_m2_final: '', active: true }

export default function CvPrecificacao() {
  const [rows, setRows] = useState<any[]>([])
  const [form, setForm] = useState<any>(emptyForm)
  const [editing, setEditing] = useState<any | null>(null)
  const [msg, setMsg] = useState('')
  const [loading, setLoading] = useState(false)

  useEffect(() => { load() }, [])

  async function load() {
    setLoading(true)
    const user_id = await getUserId()
    let query = supabase.from('service_prices').select('*').order('name')
    if (user_id) query = query.eq('user_id', user_id)
    const { data, error } = await query
    if (error) {
      // fallback sem filtro user_id (tabela legada)
      const r2 = await supabase.from('service_prices').select('*').order('name')
      setRows(r2.data || [])
    } else {
      setRows(data || [])
    }
    setLoading(false)
  }

  function reset() {
    setEditing(null)
    setForm(emptyForm)
  }

  function edit(r: any) {
    setEditing(r)
    setForm({
      name: r.name || '',
      pricing_type: r.pricing_type || 'm2',
      price_m2_partner: String(r.price_m2_partner ?? ''),
      price_m2_final: String(r.price_m2_final ?? ''),
      active: r.active !== false
    })
    window.scrollTo({ top: 0, behavior: 'smooth' })
  }

  async function save(e: React.FormEvent) {
    e.preventDefault()
    setMsg('')
    const user_id = await getUserId()
    const payload: any = {
      name: form.name,
      pricing_type: form.pricing_type,
      price_m2_partner: brNumber(form.price_m2_partner),
      price_m2_final: brNumber(form.price_m2_final),
      active: form.active
    }
    if (user_id) payload.user_id = user_id

    const res = editing
      ? await supabase.from('service_prices').update(payload).eq('id', editing.id)
      : await supabase.from('service_prices').insert(payload)

    if (res.error) { setMsg('Erro ao salvar: ' + res.error.message); return }
    setMsg(editing ? 'Serviço atualizado.' : 'Serviço cadastrado.')
    reset()
    load()
  }

  async function remove(id: string) {
    if (!confirm('Remover este serviço/preço?')) return
    await supabase.from('service_prices').delete().eq('id', id)
    load()
  }

  async function toggle(r: any) {
    await supabase.from('service_prices').update({ active: !r.active }).eq('id', r.id)
    load()
  }

  return (
    <div className="space-y-4">
      <div className="panel">
        <h3>Precificação (Comunicação Visual)</h3>
        <p className="mb-4 text-sm text-gray-500">Cadastre serviços cobrados por m² ou por quantidade/unidade. Usado nos orçamentos e OS de produção.</p>
        {msg && <p className="mb-3 rounded-xl bg-yellow-50 p-3 text-sm text-yellow-800">{msg}</p>}

        <form onSubmit={save} className="grid gap-3 md:grid-cols-6">
          <div className="md:col-span-2">
            <label className="label">Serviço</label>
            <input className="input" placeholder="Ex: Lona, ACM, Adesivo, Banner..." value={form.name} onChange={e => setForm({ ...form, name: e.target.value })} required />
          </div>
          <div>
            <label className="label">Tipo de cobrança</label>
            <select className="input" value={form.pricing_type} onChange={e => setForm({ ...form, pricing_type: e.target.value })}>
              {pricingTypes.map(t => <option key={t.value} value={t.value}>{t.label}</option>)}
            </select>
          </div>
          <div>
            <label className="label">Valor terceiro / {unitLabel(form.pricing_type)}</label>
            <input className="input" placeholder="0,00" value={form.price_m2_partner} onChange={e => setForm({ ...form, price_m2_partner: e.target.value })} required />
          </div>
          <div>
            <label className="label">Valor cliente final / {unitLabel(form.pricing_type)}</label>
            <input className="input" placeholder="0,00" value={form.price_m2_final} onChange={e => setForm({ ...form, price_m2_final: e.target.value })} required />
          </div>
          <div className="flex items-end gap-2">
            <button className="btn w-full" type="submit">{editing ? 'Salvar' : 'Adicionar'}</button>
          </div>
          {editing && (
            <div className="md:col-span-6">
              <button type="button" className="btn2" onClick={reset}>Cancelar edição</button>
            </div>
          )}
        </form>
      </div>

      <div className="panel overflow-x-auto">
        <div className="mb-3 flex items-center justify-between gap-3">
          <h3 className="mb-0">Serviços cadastrados</h3>
          <span className="text-sm text-gray-500">{loading ? 'Carregando...' : `${rows.length} item(ns)`}</span>
        </div>
        <table className="w-full min-w-[720px] text-sm">
          <thead>
            <tr>
              <th>Serviço</th>
              <th>Tipo</th>
              <th>Terceiro</th>
              <th>Cliente final</th>
              <th>Status</th>
              <th>Ações</th>
            </tr>
          </thead>
          <tbody>
            {rows.map(r => (
              <tr key={r.id}>
                <td className="font-semibold">{r.name}</td>
                <td>{r.pricing_type === 'quantity' ? 'Por quantidade' : 'Por m²'}</td>
                <td>{money(r.price_m2_partner)} / {unitLabel(r.pricing_type)}</td>
                <td>{money(r.price_m2_final)} / {unitLabel(r.pricing_type)}</td>
                <td>
                  <span className={r.active ? 'tag-green' : 'tag-red'}>{r.active ? 'Ativo' : 'Inativo'}</span>
                </td>
                <td>
                  <div className="flex flex-wrap gap-2">
                    <button className="btn2" onClick={() => edit(r)}>Editar</button>
                    <button className="btn2" onClick={() => toggle(r)}>{r.active ? 'Desativar' : 'Ativar'}</button>
                    <button className="btn-danger" onClick={() => remove(r.id)}>Remover</button>
                  </div>
                </td>
              </tr>
            ))}
            {rows.length === 0 && !loading && (
              <tr><td colSpan={6} className="py-6 text-center text-gray-500">Nenhuma precificação cadastrada.</td></tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  )
}
