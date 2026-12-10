import { useEffect, useMemo, useState } from 'react'
import { supabase } from '../lib/supabase'

const statuses = ['Entrada', 'Designer', 'Produção', 'Impressão', 'Acabamento', 'Pronto', 'Entregue']

function money(v: any) {
  return Number(v || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })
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

function priorityBadge(p: string) {
  if (p === 'Urgente') return 'tag-red'
  if (p === 'Alta') return 'tag-yellow'
  return 'tag-green'
}

export default function CvKanban() {
  const [rows, setRows] = useState<any[]>([])
  const [dragId, setDragId] = useState<string | null>(null)
  const [loading, setLoading] = useState(false)
  const [msg, setMsg] = useState('')

  useEffect(() => { load() }, [])

  async function load() {
    setLoading(true)
    setMsg('')
    const user_id = await getUserId()
    let q = supabase.from('production_orders').select('*').order('created_at', { ascending: false })
    if (user_id) q = q.eq('user_id', user_id)
    const { data, error } = await q
    if (error) {
      const r2 = await supabase.from('production_orders').select('*').order('created_at', { ascending: false })
      setRows((r2.data || []).filter((r: any) => !r.is_deleted))
    } else {
      setRows((data || []).filter((r: any) => !r.is_deleted))
    }
    setLoading(false)
  }

  async function drop(status: string) {
    if (!dragId) return
    const update: any = { status }
    if (status === 'Entregue') update.delivered_at = new Date().toISOString().slice(0, 10)
    const { error } = await supabase.from('production_orders').update(update).eq('id', dragId)
    if (error) setMsg('Erro ao mover: ' + error.message)
    setDragId(null)
    load()
  }

  const totals = useMemo(() => {
    return statuses.reduce((acc: any, status) => {
      const list = rows.filter(r => (r.status || 'Entrada') === status)
      acc[status] = { count: list.length, total: list.reduce((a, b) => a + Number(b.estimated_price || 0), 0) }
      return acc
    }, {})
  }, [rows])

  return (
    <div className="space-y-4">
      <div className="flex flex-col gap-3 sm:flex-row sm:items-end sm:justify-between">
        <div>
          <h2 className="text-2xl font-black">Kanban de Produção</h2>
          <p className="text-sm text-gray-500">Arraste as OS de comunicação visual entre as etapas.</p>
        </div>
        <button className="btn2" onClick={load}>{loading ? 'Atualizando...' : 'Atualizar'}</button>
      </div>

      {msg && <p className="rounded-xl bg-red-50 p-3 text-sm text-red-700">{msg}</p>}

      <div className="grid gap-3 sm:grid-cols-3">
        <div className="card"><p className="text-sm text-gray-500">Total de OS</p><p className="mt-1 text-2xl font-black">{rows.length}</p></div>
        <div className="card"><p className="text-sm text-gray-500">Em produção</p><p className="mt-1 text-2xl font-black">{rows.filter(r => ['Designer', 'Produção', 'Impressão', 'Acabamento'].includes(r.status)).length}</p></div>
        <div className="card"><p className="text-sm text-gray-500">Urgentes</p><p className="mt-1 text-2xl font-black text-red-600">{rows.filter(r => r.priority === 'Urgente').length}</p></div>
      </div>

      <div className="overflow-x-auto pb-2">
        <div className="grid min-w-[1400px] grid-cols-7 gap-3">
          {statuses.map(status => (
            <section
              key={status}
              className="min-h-[520px] rounded-2xl border border-gray-200 bg-gray-50 p-3"
              onDragOver={e => e.preventDefault()}
              onDrop={() => drop(status)}
            >
              <div className="mb-3 rounded-xl border border-gray-200 bg-white p-3">
                <div className="flex items-center justify-between gap-2">
                  <h3 className="font-black text-gray-800">{status}</h3>
                  <span className="rounded-full bg-yellow-100 px-2.5 py-1 text-xs font-bold text-yellow-800">{totals[status]?.count || 0}</span>
                </div>
                <p className="mt-1 text-xs text-gray-500">{money(totals[status]?.total || 0)}</p>
              </div>

              <div className="space-y-3">
                {rows.filter(r => (r.status || 'Entrada') === status).map(r => (
                  <article
                    key={r.id}
                    draggable
                    onDragStart={() => setDragId(r.id)}
                    className={`cursor-grab rounded-xl border bg-white p-3 shadow-sm active:cursor-grabbing ${r.priority === 'Urgente' ? 'border-red-300' : 'border-gray-200'}`}
                  >
                    <div className="mb-2 flex items-start justify-between gap-2">
                      <div className="min-w-0">
                        <p className="font-black text-gray-900">{r.os_number || 'OS'}</p>
                        <p className="truncate text-sm text-gray-700">{r.service || r.service_type || '-'}</p>
                        <p className="truncate text-xs text-gray-500">{r.customer_name || 'Sem cliente'}</p>
                      </div>
                      <span className={priorityBadge(r.priority || 'Média')}>{r.priority || 'Média'}</span>
                    </div>
                    <div className="flex flex-wrap gap-2 text-xs">
                      <span className="tag-yellow">{money(r.estimated_price)}</span>
                      {r.due_date && <span className="rounded-full bg-gray-100 px-2 py-1 text-gray-600">Entrega: {brDate(r.due_date)}</span>}
                    </div>
                    {(r.designer_responsible || r.printer_responsible) && (
                      <div className="mt-2 space-y-0.5 text-[11px] text-gray-500">
                        {r.designer_responsible && <p>Designer: <span className="text-gray-700">{r.designer_responsible}</span></p>}
                        {r.printer_responsible && <p>Impressor: <span className="text-gray-700">{r.printer_responsible}</span></p>}
                      </div>
                    )}
                  </article>
                ))}
                {rows.filter(r => (r.status || 'Entrada') === status).length === 0 && (
                  <div className="rounded-xl border border-dashed border-gray-300 p-4 text-center text-xs text-gray-400">Arraste uma OS para cá</div>
                )}
              </div>
            </section>
          ))}
        </div>
      </div>

      <p className="text-xs text-gray-400 sm:hidden">Dica: no celular, arraste deslizando horizontalmente para ver todas as colunas.</p>
    </div>
  )
}
