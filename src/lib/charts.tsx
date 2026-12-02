// ── Gráficos SVG estilo Power BI (sem dependências externas) ────────────────

import React from 'react'

const PALETA = ['#34d399', '#38bdf8', '#fbbf24', '#f472b6', '#a78bfa', '#fb7185', '#2dd4bf', '#facc15']

export function corDoIndice(i: number) {
  return PALETA[i % PALETA.length]
}

function formatarCurto(v: number) {
  const abs = Math.abs(v)
  if (abs >= 1_000_000) return `${(v / 1_000_000).toFixed(1).replace('.', ',')}mi`
  if (abs >= 1_000) return `${(v / 1_000).toFixed(1).replace('.', ',')}k`
  return String(Math.round(v))
}

// ── Linha/área com até 2 séries ─────────────────────────────────────────────
export function LineChart({
  labels,
  series,
  height = 230
}: {
  labels: string[]
  series: { nome: string; valores: number[]; cor: string }[]
  height?: number
}) {
  const w = 720
  const h = height
  const padL = 46
  const padR = 12
  const padT = 14
  const padB = 26
  const iw = w - padL - padR
  const ih = h - padT - padB

  const max = Math.max(1, ...series.flatMap(s => s.valores))
  const n = Math.max(1, labels.length - 1)

  const pontos = (valores: number[]) =>
    valores.map((v, i) => [padL + (i / n) * iw, padT + ih - (v / max) * ih] as const)

  const linha = (pts: readonly (readonly [number, number])[]) =>
    pts.map((p, i) => `${i === 0 ? 'M' : 'L'}${p[0].toFixed(1)},${p[1].toFixed(1)}`).join(' ')

  const area = (pts: readonly (readonly [number, number])[]) =>
    pts.length ? `${linha(pts)} L${pts[pts.length - 1][0].toFixed(1)},${padT + ih} L${padL},${padT + ih} Z` : ''

  const passo = Math.max(1, Math.ceil(labels.length / 8))

  return (
    <svg viewBox={`0 0 ${w} ${h}`} className="w-full" style={{ height }} role="img">
      <defs>
        {series.map((s, i) => (
          <linearGradient key={i} id={`grad-${i}-${s.nome.replace(/\W/g, '')}`} x1="0" y1="0" x2="0" y2="1">
            <stop offset="0%" stopColor={s.cor} stopOpacity="0.35" />
            <stop offset="100%" stopColor={s.cor} stopOpacity="0.02" />
          </linearGradient>
        ))}
      </defs>

      {[0, 0.25, 0.5, 0.75, 1].map(t => {
        const y = padT + ih - t * ih
        return (
          <g key={t}>
            <line x1={padL} y1={y} x2={w - padR} y2={y} stroke="#334155" strokeWidth="0.7" strokeDasharray="3 4" />
            <text x={padL - 6} y={y + 3} textAnchor="end" fontSize="9" fill="#64748b">{formatarCurto(max * t)}</text>
          </g>
        )
      })}

      {labels.map((l, i) =>
        i % passo === 0 ? (
          <text key={i} x={padL + (i / n) * iw} y={h - 8} textAnchor="middle" fontSize="9" fill="#64748b">{l}</text>
        ) : null
      )}

      {series.map((s, i) => {
        const pts = pontos(s.valores)
        return (
          <g key={s.nome}>
            <path d={area(pts)} fill={`url(#grad-${i}-${s.nome.replace(/\W/g, '')})`} />
            <path d={linha(pts)} fill="none" stroke={s.cor} strokeWidth="2.2" strokeLinejoin="round" strokeLinecap="round" />
            {pts.map((p, j) => (
              <circle key={j} cx={p[0]} cy={p[1]} r="2.4" fill={s.cor}>
                <title>{`${labels[j]} — ${s.nome}: ${s.valores[j].toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}`}</title>
              </circle>
            ))}
          </g>
        )
      })}
    </svg>
  )
}

// ── Barras agrupadas (entradas x saídas) ────────────────────────────────────
export function BarChart({
  labels,
  entradas,
  saidas,
  height = 210
}: {
  labels: string[]
  entradas: number[]
  saidas: number[]
  height?: number
}) {
  const w = 720
  const h = height
  const padL = 46
  const padR = 12
  const padT = 14
  const padB = 26
  const iw = w - padL - padR
  const ih = h - padT - padB
  const max = Math.max(1, ...entradas, ...saidas)
  const n = labels.length || 1
  const slot = iw / n
  const bw = Math.max(2, Math.min(14, slot * 0.32))
  const passo = Math.max(1, Math.ceil(n / 8))

  return (
    <svg viewBox={`0 0 ${w} ${h}`} className="w-full" style={{ height }} role="img">
      {[0, 0.5, 1].map(t => {
        const y = padT + ih - t * ih
        return (
          <g key={t}>
            <line x1={padL} y1={y} x2={w - padR} y2={y} stroke="#334155" strokeWidth="0.7" strokeDasharray="3 4" />
            <text x={padL - 6} y={y + 3} textAnchor="end" fontSize="9" fill="#64748b">{formatarCurto(max * t)}</text>
          </g>
        )
      })}
      {labels.map((l, i) => {
        const x = padL + i * slot + slot / 2
        const he = (entradas[i] / max) * ih
        const hs = (saidas[i] / max) * ih
        return (
          <g key={i}>
            <rect x={x - bw - 1.5} y={padT + ih - he} width={bw} height={he} rx="2" fill="#34d399">
              <title>{`${l} — Entradas: ${entradas[i].toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}`}</title>
            </rect>
            <rect x={x + 1.5} y={padT + ih - hs} width={bw} height={hs} rx="2" fill="#f43f5e">
              <title>{`${l} — Saídas: ${saidas[i].toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })}`}</title>
            </rect>
            {i % passo === 0 && (
              <text x={x} y={h - 8} textAnchor="middle" fontSize="9" fill="#64748b">{l}</text>
            )}
          </g>
        )
      })}
    </svg>
  )
}

// ── Rosca (composição) ──────────────────────────────────────────────────────
export function DonutChart({
  dados,
  tamanho = 170
}: {
  dados: { label: string; valor: number }[]
  tamanho?: number
}) {
  const total = dados.reduce((a, d) => a + d.valor, 0)
  const r = 60
  const c = 2 * Math.PI * r
  let acumulado = 0

  if (!total) {
    return (
      <div className="flex h-[170px] items-center justify-center text-sm text-slate-500">Sem dados no período.</div>
    )
  }

  return (
    <div className="flex flex-wrap items-center gap-4">
      <svg viewBox="0 0 160 160" style={{ width: tamanho, height: tamanho }} role="img">
        <g transform="translate(80,80) rotate(-90)">
          {dados.map((d, i) => {
            const frac = d.valor / total
            const dash = `${frac * c} ${c}`
            const el = (
              <circle
                key={d.label}
                r={r}
                fill="none"
                stroke={corDoIndice(i)}
                strokeWidth="22"
                strokeDasharray={dash}
                strokeDashoffset={-acumulado * c}
              >
                <title>{`${d.label}: ${d.valor.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })} (${(frac * 100).toFixed(0)}%)`}</title>
              </circle>
            )
            acumulado += frac
            return el
          })}
        </g>
        <text x="80" y="76" textAnchor="middle" fontSize="10" fill="#94a3b8">Total</text>
        <text x="80" y="92" textAnchor="middle" fontSize="13" fontWeight="700" fill="#e2e8f0">
          {formatarCurto(total)}
        </text>
      </svg>
      <ul className="min-w-40 flex-1 space-y-1.5 text-xs">
        {dados.map((d, i) => (
          <li key={d.label} className="flex items-center justify-between gap-3">
            <span className="flex min-w-0 items-center gap-2">
              <span className="h-2.5 w-2.5 shrink-0 rounded-sm" style={{ background: corDoIndice(i) }} />
              <span className="truncate text-slate-300" title={d.label}>{d.label}</span>
            </span>
            <b className="shrink-0 text-slate-200">{((d.valor / total) * 100).toFixed(0)}%</b>
          </li>
        ))}
      </ul>
    </div>
  )
}

// ── Barras horizontais (top N) ──────────────────────────────────────────────
export function HBarChart({ dados, formato = 'money' }: { dados: { label: string; valor: number }[]; formato?: 'money' | 'num' }) {
  const max = Math.max(1, ...dados.map(d => d.valor))
  if (!dados.length) return <p className="text-sm text-slate-500">Sem dados no período.</p>
  return (
    <ul className="space-y-2.5">
      {dados.map((d, i) => (
        <li key={d.label} className="text-xs">
          <div className="mb-1 flex items-center justify-between gap-2">
            <span className="truncate text-slate-300" title={d.label}>{d.label}</span>
            <b className="shrink-0 text-slate-100">
              {formato === 'money' ? d.valor.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }) : d.valor}
            </b>
          </div>
          <div className="h-2 overflow-hidden rounded-full bg-slate-800">
            <div
              className="h-2 rounded-full transition-all"
              style={{ width: `${Math.max(3, (d.valor / max) * 100)}%`, background: corDoIndice(i) }}
            />
          </div>
        </li>
      ))}
    </ul>
  )
}

// ── Sparkline para cards ────────────────────────────────────────────────────
export function Sparkline({ valores, cor = '#34d399' }: { valores: number[]; cor?: string }) {
  if (valores.length < 2) return null
  const w = 120
  const h = 30
  const max = Math.max(1, ...valores)
  const pts = valores.map((v, i) => `${(i / (valores.length - 1)) * w},${h - (v / max) * (h - 4) - 2}`).join(' ')
  return (
    <svg viewBox={`0 0 ${w} ${h}`} className="h-7 w-24" aria-hidden="true">
      <polyline points={pts} fill="none" stroke={cor} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  )
}

// ── Card KPI com delta e sparkline ──────────────────────────────────────────
export function KpiCard({
  titulo,
  valor,
  delta,
  serie,
  cor = '#34d399',
  icone: Icon,
  detalhe
}: {
  titulo: string
  valor: string
  delta?: number | null
  serie?: number[]
  cor?: string
  icone?: any
  detalhe?: string
}) {
  const sobe = delta != null && delta >= 0
  return (
    <div className="card flex flex-col gap-2">
      <div className="flex items-start justify-between gap-2">
        <p className="text-xs font-medium uppercase tracking-wide text-slate-400">{titulo}</p>
        {Icon && <Icon size={17} style={{ color: cor }} />}
      </div>
      <strong className="text-xl" style={{ color: cor }}>{valor}</strong>
      <div className="flex items-end justify-between gap-2">
        <div className="min-w-0">
          {delta != null && (
            <span className={`text-xs font-bold ${sobe ? 'text-emerald-400' : 'text-red-400'}`}>
              {sobe ? '▲' : '▼'} {Math.abs(delta).toFixed(1).replace('.', ',')}%
            </span>
          )}
          {detalhe && <p className="truncate text-[11px] text-slate-500" title={detalhe}>{detalhe}</p>}
        </div>
        {serie && <Sparkline valores={serie} cor={cor} />}
      </div>
    </div>
  )
}

// ── Legenda de séries ───────────────────────────────────────────────────────
export function Legenda({ series }: { series: { nome: string; cor: string }[] }) {
  return (
    <div className="flex flex-wrap gap-3 text-xs text-slate-400">
      {series.map(s => (
        <span key={s.nome} className="flex items-center gap-1.5">
          <span className="h-2 w-4 rounded-sm" style={{ background: s.cor }} />
          {s.nome}
        </span>
      ))}
    </div>
  )
}
