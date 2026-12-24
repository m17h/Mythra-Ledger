/** After choosing a file, folder or address: what to take out of it, with a preview. */
import { region } from '@core/locale/region'
import { countText } from '@core/format'
import { useEffect, useRef, useState } from 'react'
import type { Choice, CsvOptions, FileContent, QueryDef } from '@core/query'
import { Field, Modal } from '../dialogs/Modal'
import { errorText } from '../audit/parts'
import { useDoc } from '../state/doc'
import { Check, Choices, Problem, useTask } from '../whatif/parts'
import { dataApi } from './access'
import { closeView, currentSession, finishDraft, finishTo, newDraft, openView, problemText, stopSession, withDraft, type Draft } from './getData'
import { failure, queriesOf } from './queries'
import { Cancelled } from './queryRun'
import type { Outside, Preview } from './queryServe'
import { got } from './readBook'
import { QueryGrid } from './QueryGrid'
import { CsvFields } from './SourceForm'
import { LOCALES } from './stepText'

const SHOWN = 200

/** Text files with semicolons mostly come from places where the comma is in the numbers. */
const guessLocale = (c: FileContent): string | undefined => {
  const own = region().tag
  return c.as === 'csv' && c.csv?.delimiter === ';' && !own.startsWith('en') ? LOCALES.find(([l]) => l === own)?.[0] ?? LOCALES.find(([l]) => l.startsWith(own.slice(0, 2)))?.[0] : undefined
}

export function Navigator({ source: from, name }: { source: Outside; name: string }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook), [source, setSource] = useState(from), [list, setList] = useState<(Choice & { source?: Outside })[] | null>(null), [at, setAt] = useState(0)
  const [csv, setCsv] = useState<CsvOptions | null>(null), [headers, setHeaders] = useState<'auto' | 'yes' | 'no'>('auto'), [locale, setLocale] = useState<string | undefined>(undefined)
  const [draft, setDraft] = useState<Draft | null>(null), [view, setView] = useState<Preview | null>(null), [error, setError] = useState(''), [busy, setBusy] = useState(true)
  const task = useTask(), newest = useRef(0), [round, setRound] = useState(0)
  const choice = list?.[at]

  useEffect(() => {
    let live = true
    setBusy(true); setError(''); setList(null); setAt(0)
    const look = async (): Promise<(Choice & { source?: Outside })[]> => {
      if (source.kind !== 'sqlite') return currentSession().choices(source)
      const tables = await got(dataApi()?.sqliteTables(crypto.randomUUID(), source.path))
      if (!tables.length) throw new Error('The database has no tables.')
      return tables.map((t) => ({ label: t.name, detail: t.view ? 'View' : 'Table', content: { as: 'csv' }, headers: true, source: { ...source, table: t.name } }))
    }
    const timer = setTimeout(() => look().then((l) => {
      if (!live) return
      setList(l)
      const [c] = l
      if (c.content.as === 'csv' && source.kind !== 'sqlite') { setCsv(c.content.csv ?? {}); setLocale(guessLocale(c.content)) } else setCsv(null)
      if (!l.length) { setBusy(false); setError('There is nothing in it that could be loaded.') }
    }, (e) => { if (live) { setBusy(false); setView(null); setDraft(null); setError(e instanceof Cancelled ? 'Reading was stopped.' : errorText(e)) } }), source === from ? 0 : 400)
    return () => { live = false; clearTimeout(timer) }
  }, [source, round]) // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    if (!choice) return
    const n = ++newest.current
    setBusy(true); setError('')
    void (async () => {
      const content: FileContent = choice.content.as === 'csv' && csv ? { as: 'csv', csv } : choice.content
      const mine: Outside = choice.source ?? ({ ...source, content } as Outside)
      const first = await currentSession().first(mine, !!choice.headers, locale, headers === 'auto' ? undefined : headers === 'yes')
      const title = source.kind === 'file' && (content.as === 'csv' || content.as === 'json') ? name : source.kind === 'folder' ? name : choice.label || name
      const d: Draft = newDraft(wb, title, first.source, first.steps), queries: QueryDef[] = withDraft(wb, d)
      const r = await currentSession().run(queries, d.id, { limit: SHOWN }).catch((e) => { throw e instanceof Cancelled ? e : new Error(failure(queriesOf(wb), d.id, e)) })
      if (newest.current === n) { setDraft(d); setView(r) }
    })().catch((e) => { if (newest.current === n) { setView(null); setDraft(null); setError(e instanceof Cancelled ? 'Reading was stopped.' : errorText(e)) } }).finally(() => { if (newest.current === n) setBusy(false) })
  }, [choice, csv, headers, locale]) // eslint-disable-line react-hooks/exhaustive-deps

  const off = !draft || busy || task.busy
  const finish = (go: () => Promise<unknown>) => task.go(async () => { try { await go() } catch (e) { const t = problemText(e); if (t) throw new Error(t) } })
  const place = source.kind === 'web' ? source.url : 'path' in source ? source.path : ''
  return (
    <Modal title={`Get Data – ${name}`} width={920} onCancel={() => { closeView(); return false }} cancelLabel="Cancel" footer={
      <>
        <span className="left muted small gd-state" role="status">{task.busy ? 'Loading…' : busy ? 'Reading…' : view ? `${countText(view.columns.length)} columns, ${countText(view.total)} rows` : ''}{(busy || task.busy) && <button type="button" className="link-btn" onClick={() => stopSession()}>Stop</button>}</span>
        <button type="button" className="btn" disabled={off} onClick={() => draft && openView({ kind: 'editor', draft })}>Transform Data</button>
        <button type="button" className="btn" disabled={off} onClick={() => finish(() => finishTo(draft!))}>Load To…</button>
        <button type="button" className="btn primary" disabled={off} onClick={() => finish(() => finishDraft(draft!, {}))}>Load</button>
      </>
    }>
      <p className="muted small gd-place" title={place}>{place}</p>
      <div className={`gd-nav ${list && list.length > 1 ? '' : 'single'}`}>
        {list && list.length > 1 && <Choices items={list.map((c) => `${c.label}  (${c.detail})`)} at={at} onPick={setAt} label="What to load" height={380} />}
        <div className="gd-nav-right">
          <div className="gd-options">
            {source.kind === 'folder' && <><Field label="Files whose name fits:"><input value={source.pattern ?? ''} onChange={(e) => setSource({ ...source, pattern: e.target.value || undefined })} /></Field><Check label="Also in folders below" checked={!!source.deep} onChange={(v) => setSource({ ...source, deep: v || undefined })} /></>}
            {csv && <CsvFields value={csv} onChange={setCsv} />}
            {choice && !choice.headers && choice.content.as !== 'json' && <Field label="First row:"><select value={headers} onChange={(e) => setHeaders(e.target.value as typeof headers)}><option value="auto">Headers, if it looks like it</option><option value="yes">Holds the headers</option><option value="no">Is data</option></select></Field>}
            {source.kind !== 'sqlite' && <Field label="Numbers and dates as in:"><select value={locale ?? 'en-US'} onChange={(e) => setLocale(e.target.value === 'en-US' ? undefined : e.target.value)}>{LOCALES.map(([v, t]) => <option key={v} value={v}>{t}</option>)}</select></Field>}
          </div>
          {error ? <div className="gd-problem" role="alert"><span>{error}</span><button type="button" className="btn" onClick={() => { currentSession().forget(); setRound((r) => r + 1) }}>Try Again</button></div>
            : <div className={busy ? 'gd-view busy' : 'gd-view'}><QueryGrid columns={view?.columns ?? []} rows={view?.rows ?? []} locale={locale} /></div>}
        </div>
      </div>
      <Problem text={task.error} />
    </Modal>
  )
}
