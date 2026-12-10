import { useEffect, useMemo, useState } from 'react'
import { supabase } from '../lib/supabase'

function money(v: any) {
  return Number(v || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })
}
function brNumber(v: any) {
  return Number(String(v ?? '').replace(/\./g, '').replace(',', '.')) || 0
}
function onlyNumbers(v: string) {
  return String(v || '').replace(/\D/g, '')
}
function cmToM(v: any) {
  return brNumber(v) / 100
}
function formatDateBR(v?: string | null) {
  if (!v) return '-'
  const s = String(v).slice(0, 10)
  const [y, m, d] = s.split('-')
  return y && m && d ? `${d}/${m}/${y}` : '-'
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

type QuoteItem = {
  localId: string
  service_price_id: string
  service_name: string
  pricing_type: string
  width_cm: string
  height_cm: string
  quantity: string
  unit_price: number
  manual_price: string
  observation: string
}

function newItem(): QuoteItem {
  return {
    localId: `item-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
    service_price_id: '',
    service_name: '',
    pricing_type: 'm2',
    width_cm: '',
    height_cm: '',
    quantity: '1',
    unit_price: 0,
    manual_price: '',
    observation: ''
  }
}

export default function PortalTerceiro() {
  const [step, setStep] = useState<'login' | 'panel'>('login')
  const [customer, setCustomer] = useState<any>(null)
  const [company, setCompany] = useState('')
  const [phone, setPhone] = useState('')
  const [services, setServices] = useState<any[]>([])
  const [orders, setOrders] = useState<any[]>([])
  const [installations, setInstallations] = useState<any[]>([])
  const [msg, setMsg] = useState('')
  const [errorMsg, setErrorMsg] = useState('')
  const [loading, setLoading] = useState(false)
  const [items, setItems] = useState<QuoteItem[]>([newItem()])
  const [projectName, setProjectName] = useState('')
  const [description, setDescription] = useState('')
  const [file, setFile] = useState<File | null>(null)
  const [showValues, setShowValues] = useState(true)

  useEffect(() => {
    // carrega serviços gerais (fallback); após login recarrega por user_id do cliente
    supabase
      .from('service_prices')
      .select('*')
      .eq('active', true)
      .order('name')
      .then(({ data }) => setServices(data || []))
  }, [])

  function protectedMoney(v: any) {
    return showValues ? money(v) : 'R$ ••••••'
  }

  async function login(e: React.FormEvent) {
    e.preventDefault()
    setErrorMsg('')
    setMsg('')
    const phoneDigits = onlyNumbers(phone)
    if (!company.trim() || !phoneDigits) {
      setErrorMsg('Informe o nome da empresa e o telefone.')
      return
    }

    // Login por empresa + telefone (regra do sistema). Fallback por nome.
    let found: any = null

    const byCompany = await supabase
      .from('customers')
      .select('*')
      .ilike('company', company.trim())
      .limit(20)

    if (!byCompany.error && byCompany.data) {
      found = byCompany.data.find((c: any) => onlyNumbers(c.phone || '') === phoneDigits)
    }

    if (!found) {
      const byName = await supabase
        .from('customers')
        .select('*')
        .ilike('name', company.trim())
        .limit(20)
      if (!byName.error && byName.data) {
        found = byName.data.find((c: any) => onlyNumbers(c.phone || '') === phoneDigits)
      }
    }

    if (!found) {
      // tentativa mais flexível: busca por telefone e confere empresa/nome
      const byPhone = await supabase
        .from('customers')
        .select('*')
        .limit(200)
      if (!byPhone.error && byPhone.data) {
        const companyNorm = company.trim().toLowerCase()
        found = byPhone.data.find((c: any) => {
          const samePhone = onlyNumbers(c.phone || '') === phoneDigits
          const sameCompany = String(c.company || '').trim().toLowerCase() === companyNorm
          const sameName = String(c.name || '').trim().toLowerCase() === companyNorm
          return samePhone && (sameCompany || sameName)
        })
      }
    }

    if (!found) {
      setErrorMsg('Empresa ou telefone inválido. Confira os dados cadastrados no sistema.')
      return
    }

    setCustomer(found)
    setStep('panel')
    await loadData(found)
  }

  async function loadData(cust: any) {
    const cid = cust.id
    const uid = cust.user_id

    // Serviços (precificação) do mesmo usuário/loja
    let sq = supabase.from('service_prices').select('*').eq('active', true).order('name')
    if (uid) sq = sq.eq('user_id', uid)
    const sr = await sq
    if (!sr.error && sr.data && sr.data.length > 0) setServices(sr.data)
    else {
      const sr2 = await supabase.from('service_prices').select('*').eq('active', true).order('name')
      if (sr2.data) setServices(sr2.data)
    }

    let oq = supabase.from('production_orders').select('*').eq('customer_id', cid).order('created_at', { ascending: false })
    if (uid) oq = oq.eq('user_id', uid)
    const or = await oq
    let list = (or.data || []).filter((r: any) => !r.is_deleted)

    // fallback: tentar por nome/telefone se não achou por customer_id
    if (list.length === 0) {
      let q2 = supabase.from('production_orders').select('*').order('created_at', { ascending: false }).limit(200)
      if (uid) q2 = q2.eq('user_id', uid)
      const r2 = await q2
      const phoneDigits = onlyNumbers(cust.phone || '')
      const companyNorm = String(cust.company || cust.name || '').trim().toLowerCase()
      list = (r2.data || []).filter((r: any) => {
        if (r.is_deleted) return false
        const sameId = r.customer_id === cid
        const samePhone = phoneDigits && onlyNumbers(r.phone || '') === phoneDigits
        const sameName = companyNorm && String(r.customer_name || '').trim().toLowerCase() === companyNorm
        return sameId || samePhone || sameName
      })
    }
    setOrders(list)

    // instalações
    let iq = supabase.from('installations').select('*').order('installation_date', { ascending: true })
    if (uid) iq = iq.eq('user_id', uid)
    const ir = await iq
    const orderIds = new Set(list.map((o: any) => o.id))
    const inst = (ir.data || []).filter((i: any) => i.customer_id === cid || (i.production_order_id && orderIds.has(i.production_order_id)) || (i.service_order_id && orderIds.has(i.service_order_id)))
    setInstallations(inst)
  }

  function logout() {
    setCustomer(null)
    setStep('login')
    setCompany('')
    setPhone('')
    setOrders([])
    setInstallations([])
    setMsg('')
    setErrorMsg('')
  }

  function calcItem(item: QuoteItem) {
    const service = services.find(s => s.id === item.service_price_id)
    const widthM = cmToM(item.width_cm)
    const heightM = cmToM(item.height_cm)
    const area = widthM * heightM
    const quantity = Math.max(brNumber(item.quantity) || 1, 1)
    const unitPrice = Number(item.unit_price || service?.price_m2_final || 0)
    const isQty = (item.pricing_type || service?.pricing_type) === 'quantity'
    const autoTotal = isQty ? quantity * unitPrice : area * quantity * unitPrice
    const manual = brNumber(item.manual_price)
    const total = manual > 0 ? manual : autoTotal
    return { service, widthM, heightM, area, quantity, unitPrice, autoTotal, total, isQty }
  }

  const totalOrcamento = useMemo(() => items.reduce((sum, item) => sum + calcItem(item).total, 0), [items, services])

  function updateItem(localId: string, patch: Partial<QuoteItem>) {
    setItems(prev => prev.map(it => {
      if (it.localId !== localId) return it
      const next = { ...it, ...patch }
      // se trocou serviço, preenche dados
      if (patch.service_price_id) {
        const svc = services.find(s => s.id === patch.service_price_id)
        if (svc) {
          next.service_name = svc.name
          next.pricing_type = svc.pricing_type || 'm2'
          next.unit_price = Number(svc.price_m2_final || 0)
        }
      }
      return next
    }))
  }

  function addItem() { setItems(prev => [...prev, newItem()]) }
  function removeItem(localId: string) { setItems(prev => prev.length === 1 ? prev : prev.filter(i => i.localId !== localId)) }

  async function uploadProjectImage(f: File, osNumber: string) {
    try {
      if (!f.type.startsWith('image/')) return null
      if (f.size > 20 * 1024 * 1024) { setErrorMsg('Imagem muito grande (máx 20MB).'); return null }
      const ext = f.name.split('.').pop()?.toLowerCase() || 'jpg'
      const path = `portal/${osNumber}/projeto-${Date.now()}.${ext}`
      const { error } = await supabase.storage.from('os-files').upload(path, f, { upsert: false, contentType: f.type || 'image/jpeg' })
      if (error) {
        // não bloqueia o envio do pedido
        console.warn('upload falhou', error.message)
        return null
      }
      const { data } = supabase.storage.from('os-files').getPublicUrl(path)
      return { url: data.publicUrl, name: f.name, path }
    } catch {
      return null
    }
  }

  async function submitOrder(e: React.FormEvent) {
    e.preventDefault()
    if (!customer) return
    setErrorMsg('')
    setMsg('')
    setLoading(true)
    try {
      const normalized = items.map((item, idx) => {
        const c = calcItem(item)
        const svc = c.service
        if (!svc) throw new Error(`Selecione o serviço do item ${idx + 1}.`)
        if (!c.isQty && (!item.width_cm || !item.height_cm)) throw new Error(`Informe as medidas do item ${idx + 1}.`)
        return {
          service_price_id: svc.id,
          service_name: svc.name,
          pricing_type: svc.pricing_type || 'm2',
          quantity: c.quantity,
          width_cm: brNumber(item.width_cm),
          height_cm: brNumber(item.height_cm),
          width_m: c.widthM,
          height_m: c.heightM,
          area_m2: c.area,
          unit_price: c.unitPrice,
          price_m2: c.unitPrice,
          estimated_price: c.total,
          observation: item.observation || null
        }
      })

      const os_number = await nextProductionOsNumber()
      let image: any = null
      if (file) image = await uploadProjectImage(file, os_number)

      const total = normalized.reduce((s, it) => s + Number(it.estimated_price || 0), 0)
      const first = normalized[0]
      const payload: any = {
        os_number,
        user_id: customer.user_id || null,
        customer_id: customer.id,
        customer_name: customer.company || customer.name || 'Cliente',
        phone: customer.phone || null,
        service: first.service_name || 'Serviço',
        service_type: first.service_name || 'Serviço',
        measures: first.pricing_type === 'quantity'
          ? `${first.quantity} unidade(s)`
          : `${Number(first.width_cm || 0).toFixed(0)}x${Number(first.height_cm || 0).toFixed(0)}cm`,
        description: [projectName ? `Projeto: ${projectName}` : '', description || ''].filter(Boolean).join(' | ') || null,
        quote_items: normalized,
        estimated_price: total,
        priority: 'Média',
        status: 'Entrada',
        source: 'Portal Terceiro',
        project_image_url: image?.url || null,
        project_image_name: image?.name || null,
        project_image_path: image?.path || null,
        created_at: new Date().toISOString()
      }

      const { error } = await supabase.from('production_orders').insert(payload)
      if (error) throw new Error(error.message)

      setMsg(`Projeto enviado com sucesso! Sua OS ${os_number} foi criada e já está na produção.`)
      setItems([newItem()])
      setProjectName('')
      setDescription('')
      setFile(null)
      await loadData(customer)
      document.getElementById('rastreamento')?.scrollIntoView({ behavior: 'smooth' })
    } catch (err: any) {
      setErrorMsg(err.message || 'Erro ao enviar projeto.')
    } finally {
      setLoading(false)
    }
  }

  const totals = useMemo(() => {
    const total = orders.reduce((s, o) => s + Number(o.estimated_price || 0), 0)
    const done = orders.filter(o => ['Pronto', 'Entregue'].includes(o.status)).reduce((s, o) => s + Number(o.estimated_price || 0), 0)
    const pending = total - done
    return { total, done, pending }
  }, [orders])

  const nextInstalls = installations
    .filter(i => !['Concluído', 'Entregue', 'Instalado', 'Cancelado'].includes(i.status))
    .slice(0, 8)

  // --------- LOGIN ----------
  if (step === 'login') {
    return (
      <div className="min-h-screen bg-gray-100 text-gray-900 flex items-center justify-center p-4">
        <form onSubmit={login} className="w-full max-w-md rounded-3xl border border-gray-200 bg-white p-6 shadow-2xl">
          <div className="flex items-center gap-3">
            <div className="h-14 w-14 rounded-2xl bg-yellow-400 flex items-center justify-center font-black text-gray-900 text-2xl">C</div>
            <div>
              <h1 className="text-2xl font-black">Portal do Terceiro</h1>
              <p className="text-sm text-gray-500">Acompanhe e envie projetos</p>
            </div>
          </div>

          <p className="mt-5 text-sm text-gray-600">Entre com o <b>nome da empresa</b> e o <b>telefone</b> cadastrados.</p>

          {errorMsg && <p className="mt-4 rounded-xl bg-red-50 p-3 text-sm text-red-700">{errorMsg}</p>}

          <label className="label mt-6">Nome da empresa</label>
          <input className="input" placeholder="Ex: Minha Empresa" value={company} onChange={e => setCompany(e.target.value)} required />

          <label className="label mt-4">Telefone (somente números)</label>
          <input className="input" placeholder="Ex: 41999999999" value={phone} onChange={e => setPhone(e.target.value)} required />

          <button className="btn mt-6 w-full" type="submit">Entrar</button>

          <p className="mt-4 text-center text-xs text-gray-400">Acesso para clientes/terceiros cadastrados.</p>
        </form>
      </div>
    )
  }

  // --------- PAINEL ----------
  return (
    <div className="min-h-screen bg-gray-100 text-gray-900">
      <header className="sticky top-0 z-30 border-b border-gray-200 bg-white/95 backdrop-blur">
        <div className="mx-auto flex max-w-7xl flex-wrap items-center justify-between gap-3 px-4 py-3">
          <div className="flex items-center gap-3">
            <div className="h-10 w-10 rounded-xl bg-yellow-400 flex items-center justify-center font-black text-gray-900">C</div>
            <div>
              <p className="text-xs font-bold uppercase tracking-wide text-gray-500">Portal do Terceiro</p>
              <p className="font-black">{customer?.company || customer?.name}</p>
            </div>
          </div>
          <nav className="flex flex-wrap gap-2">
            <a className="btn2" href="#novo-projeto">Novo projeto</a>
            <a className="btn2" href="#rastreamento">Serviços</a>
            <a className="btn2" href="#agenda">Agenda</a>
            <button className="btn2" type="button" onClick={() => setShowValues(v => !v)}>{showValues ? 'Ocultar valores' : 'Mostrar valores'}</button>
            <button className="btn-danger" type="button" onClick={logout}>Sair</button>
          </nav>
        </div>
      </header>

      <main className="mx-auto max-w-7xl space-y-5 p-4 md:p-6">
        <section className="panel">
          <p className="text-sm font-bold uppercase tracking-wide text-gray-500">Área do cliente</p>
          <h2 className="mt-1 text-3xl font-black">Olá, {customer?.company || customer?.name}</h2>
          <p className="mt-1 text-sm text-gray-500">Acompanhe seus serviços, envie novos projetos e veja a agenda de entrega/instalação.</p>
        </section>

        {msg && <p className="rounded-xl border border-green-200 bg-green-50 p-3 text-sm text-green-800">{msg}</p>}
        {errorMsg && <p className="rounded-xl border border-red-200 bg-red-50 p-3 text-sm text-red-700">{errorMsg}</p>}

        <section className="grid gap-3 sm:grid-cols-4">
          <div className="card"><p className="text-sm text-gray-500">Serviços</p><p className="mt-1 text-3xl font-black">{orders.length}</p></div>
          <div className="card"><p className="text-sm text-gray-500">Valor total</p><p className="mt-1 text-2xl font-black">{protectedMoney(totals.total)}</p></div>
          <div className="card"><p className="text-sm text-gray-500">Concluídos (valor)</p><p className="mt-1 text-2xl font-black">{protectedMoney(totals.done)}</p></div>
          <div className="card"><p className="text-sm text-gray-500">Em aberto (valor)</p><p className="mt-1 text-2xl font-black">{protectedMoney(totals.pending)}</p></div>
        </section>

        {/* NOVO PROJETO */}
        <section id="novo-projeto" className="panel">
          <h3>Enviar novo projeto / orçamento</h3>
          <p className="mb-4 text-sm text-gray-500">Preencha os dados do serviço. Ao enviar, o projeto cai automaticamente na <b>Ordem de Serviço (Produção)</b> da loja.</p>

          <form onSubmit={submitOrder} className="space-y-4">
            <div className="grid gap-3 md:grid-cols-2">
              <div>
                <label className="label">Nome do projeto</label>
                <input className="input" placeholder="Ex: Fachada loja, Banner promoção..." value={projectName} onChange={e => setProjectName(e.target.value)} />
              </div>
              <div>
                <label className="label">Arquivo / arte (imagem, opcional)</label>
                <input className="input" type="file" accept="image/*,.pdf" onChange={e => setFile(e.target.files?.[0] || null)} />
                {file && <p className="mt-1 text-xs text-gray-500">Selecionado: {file.name}</p>}
              </div>
            </div>

            <div className="space-y-3">
              {items.map((item, idx) => {
                const c = calcItem(item)
                const isQty = (item.pricing_type || c.service?.pricing_type) === 'quantity'
                return (
                  <div key={item.localId} className="rounded-2xl border border-gray-200 bg-gray-50 p-4">
                    <div className="mb-3 flex items-center justify-between gap-2">
                      <p className="font-bold text-gray-800">Item {idx + 1}</p>
                      {items.length > 1 && <button type="button" className="btn-danger" onClick={() => removeItem(item.localId)}>Remover</button>}
                    </div>
                    <div className="grid gap-3 md:grid-cols-4">
                      <div className="md:col-span-2">
                        <label className="label">Serviço</label>
                        <select className="input" value={item.service_price_id} onChange={e => updateItem(item.localId, { service_price_id: e.target.value })} required>
                          <option value="">Selecione o serviço</option>
                          {services.map(s => (
                            <option key={s.id} value={s.id}>
                              {s.name} — {s.pricing_type === 'quantity' ? `${money(s.price_m2_final)}/un` : `${money(s.price_m2_final)}/m²`}
                            </option>
                          ))}
                        </select>
                      </div>
                      <div>
                        <label className="label">Quantidade</label>
                        <input className="input" value={item.quantity} onChange={e => updateItem(item.localId, { quantity: e.target.value })} placeholder="1" />
                      </div>
                      <div>
                        <label className="label">Tipo</label>
                        <div className="input flex items-center bg-white text-gray-600">{isQty ? 'Por quantidade' : 'Por m²'}</div>
                      </div>
                      <div>
                        <label className="label">Largura (cm)</label>
                        <input className="input" value={item.width_cm} onChange={e => updateItem(item.localId, { width_cm: e.target.value })} placeholder="Ex: 120" disabled={isQty} />
                      </div>
                      <div>
                        <label className="label">Altura (cm)</label>
                        <input className="input" value={item.height_cm} onChange={e => updateItem(item.localId, { height_cm: e.target.value })} placeholder="Ex: 80" disabled={isQty} />
                      </div>
                      <div className="md:col-span-2">
                        <label className="label">Observação do item</label>
                        <input className="input" value={item.observation} onChange={e => updateItem(item.localId, { observation: e.target.value })} placeholder="Cor, material, detalhe..." />
                      </div>
                    </div>
                    <div className="mt-3 flex flex-wrap items-center justify-between gap-2 text-sm">
                      <span className="text-gray-500">
                        {isQty ? `Qtd: ${c.quantity}` : `Área: ${c.area.toFixed(2)} m² • Qtd: ${c.quantity}`}
                      </span>
                      <span className="font-bold">Valor estimado: {protectedMoney(c.total)}</span>
                    </div>
                  </div>
                )
              })}
            </div>

            <div className="flex flex-wrap items-center justify-between gap-3">
              <button type="button" className="btn2" onClick={addItem}>+ Adicionar item</button>
              <p className="text-lg font-black">Total: {protectedMoney(totalOrcamento)}</p>
            </div>

            <div>
              <label className="label">Descrição geral / observações</label>
              <textarea className="input" rows={4} value={description} onChange={e => setDescription(e.target.value)} placeholder="Descreva o projeto, medidas, local de instalação, prazo desejado..." />
            </div>

            <button className="btn" type="submit" disabled={loading}>
              {loading ? 'Enviando...' : 'Enviar projeto para produção'}
            </button>
          </form>
        </section>

        {/* RASTREAMENTO */}
        <section id="rastreamento" className="panel">
          <h3>Rastreamento dos serviços</h3>
          <p className="mb-4 text-sm text-gray-500">Acompanhe o status das suas ordens de serviço.</p>

          <div className="space-y-4">
            {orders.map((o) => {
              const steps = ['Entrada', 'Designer', 'Produção', 'Impressão', 'Acabamento', 'Pronto', 'Entregue']
              const current = Math.max(0, steps.indexOf(o.status || 'Entrada'))
              const schedule = installations.find(i => i.production_order_id === o.id)
              return (
                <article key={o.id} className="rounded-2xl border border-gray-200 bg-gray-50 p-4">
                  <div className="flex flex-col gap-2 md:flex-row md:items-start md:justify-between">
                    <div>
                      <h4 className="text-lg font-black text-gray-900">{o.os_number} · {o.service || 'Serviço'}</h4>
                      <p className="text-sm text-gray-500">
                        Valor: {protectedMoney(o.estimated_price)} · Criado em {formatDateBR(String(o.created_at || '').slice(0, 10))}
                      </p>
                    </div>
                    <span className={['Pronto','Entregue'].includes(o.status) ? 'tag-green' : 'tag-yellow'}>{o.status || 'Entrada'}</span>
                  </div>

                  <div className="mt-4 grid gap-2 grid-cols-2 md:grid-cols-7">
                    {steps.map((s, i) => (
                      <div key={s} className={`rounded-xl border px-2 py-2 text-center text-xs font-semibold ${i <= current ? 'border-yellow-400 bg-yellow-100 text-yellow-900' : 'border-gray-200 bg-white text-gray-400'}`}>
                        {s}
                      </div>
                    ))}
                  </div>

                  <div className="mt-4 grid gap-3 text-sm md:grid-cols-4">
                    <p><span className="text-gray-500">Medidas:</span> {o.measures || '-'}</p>
                    <p><span className="text-gray-500">Prazo:</span> {formatDateBR(o.due_date)}</p>
                    <p><span className="text-gray-500">Entrega:</span> {formatDateBR(o.delivered_at)}</p>
                    <p><span className="text-gray-500">Arquivo/arte:</span> {o.project_image_url || o.print_file_url ? <a className="font-semibold text-yellow-700 underline" href={o.project_image_url || o.print_file_url} target="_blank" rel="noreferrer">Abrir</a> : '-'}</p>
                  </div>

                  {schedule && (
                    <div className="mt-3 rounded-xl border border-gray-200 bg-white p-3 text-sm">
                      <p className="font-semibold">Agenda: {schedule.delivery_type || 'Instalação/Entrega'}</p>
                      <p className="text-gray-600">{formatDateBR(schedule.installation_date)} {String(schedule.installation_time || '').slice(0,5)} · {schedule.status || 'Agendado'}</p>
                      {schedule.address && <p className="text-gray-500">{schedule.address}</p>}
                    </div>
                  )}

                  {o.description && <p className="mt-3 text-sm text-gray-600"><span className="font-semibold">Obs:</span> {o.description}</p>}
                </article>
              )
            })}

            {orders.length === 0 && (
              <p className="py-6 text-center text-sm text-gray-500">Nenhum serviço encontrado ainda. Envie seu primeiro projeto acima.</p>
            )}
          </div>
        </section>

        {/* AGENDA */}
        <section id="agenda" className="panel">
          <h3>Agenda de entrega / instalação</h3>
          <div className="overflow-x-auto">
            <table className="w-full min-w-[720px] text-sm">
              <thead>
                <tr>
                  <th>Data</th>
                  <th>Hora</th>
                  <th>Tipo</th>
                  <th>Status</th>
                  <th>Endereço</th>
                  <th>Responsável</th>
                </tr>
              </thead>
              <tbody>
                {installations.map((i) => (
                  <tr key={i.id}>
                    <td>{formatDateBR(i.installation_date)}</td>
                    <td>{String(i.installation_time || '').slice(0,5) || '-'}</td>
                    <td>{i.delivery_type || '-'}</td>
                    <td><span className={['Concluído','Entregue','Instalado'].includes(i.status) ? 'tag-green' : 'tag-yellow'}>{i.status || 'Agendado'}</span></td>
                    <td>{i.address || '-'}</td>
                    <td>{i.responsible || '-'}</td>
                  </tr>
                ))}
                {installations.length === 0 && (
                  <tr><td colSpan={6} className="py-6 text-center text-gray-500">Nenhum agendamento.</td></tr>
                )}
              </tbody>
            </table>
          </div>

          {nextInstalls.length > 0 && (
            <p className="mt-3 text-xs text-gray-500">Próximos agendamentos pendentes: {nextInstalls.length}</p>
          )}
        </section>

        <footer className="py-4 text-center text-xs text-gray-400">
          Portal do Terceiro • Comunicação Visual
        </footer>
      </main>
    </div>
  )
}
