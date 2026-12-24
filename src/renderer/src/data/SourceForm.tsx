/** Where a query takes its data from. */
import { useEffect, useState } from 'react'
import type { Choice, CsvOptions, FileContent, QueryDef, QuerySource } from '@core/query'
import { fileSource, folderSource, webHost, webSource } from '../../../shared/dataSources'
import { Field, Modal } from '../dialogs/Modal'
import { errorText } from '../audit/parts'
import { useDoc } from '../state/doc'
import { Check, Problem } from '../whatif/parts'
import { allow, dataApi } from './access'
import { currentSession } from './getData'
import { Delimiter } from './StepForm'
import { got } from './readBook'

export const ENCODINGS: [string, string][] = [['', 'Found out from the file'], ['utf-8', 'Unicode (UTF-8)'], ['utf-16le', 'Unicode (UTF-16)'], ['windows-1252', 'Western European (Windows)'], ['iso-8859-2', 'Central European (ISO)'], ['windows-1250', 'Central European (Windows)'], ['windows-1251', 'Cyrillic (Windows)'], ['koi8-r', 'Cyrillic (KOI8-R)'], ['windows-1253', 'Greek (Windows)'], ['windows-1254', 'Turkish (Windows)'], ['shift_jis', 'Japanese (Shift-JIS)'], ['gb18030', 'Chinese Simplified (GB18030)'], ['big5', 'Chinese Traditional (Big5)'], ['euc-kr', 'Korean'], ['macintosh', 'Western European (Mac)']]

/** Delimiter, encoding and quotation marks of a text file. */
export function CsvFields({ value, onChange }: { value: CsvOptions; onChange: (o: CsvOptions) => void }): React.JSX.Element {
  return (
    <>
      <Delimiter label="Delimiter:" value={value.delimiter ?? ','} onChange={(delimiter) => onChange({ ...value, delimiter })} />
      <Field label="File origin:"><select value={value.encoding ?? ''} onChange={(e) => { const { encoding: _e, ...rest } = value; onChange({ ...rest, ...(e.target.value ? { encoding: e.target.value } : {}) }) }}>{!ENCODINGS.some(([v]) => v === (value.encoding ?? '')) && <option value={value.encoding}>{value.encoding}</option>}{ENCODINGS.map(([v, t]) => <option key={v} value={v}>{t}</option>)}</select></Field>
    </>
  )
}
export const sameContent = (a: FileContent, b: FileContent): boolean => {
  if (a.as !== b.as) return false
  if (a.as === 'excel' && b.as === 'excel') return a.item?.kind === b.item?.kind && a.item?.name.toLowerCase() === b.item?.name.toLowerCase()
  if (a.as === 'json' && b.as === 'json') return JSON.stringify(a.path ?? []) === JSON.stringify(b.path ?? [])
  if (a.as === 'html' && b.as === 'html') return (a.table ?? 0) === (b.table ?? 0)
  return true
}

export function SourceForm({ source, queries, onOk, onCancel }: { source: QuerySource; queries: QueryDef[]; onOk: (s: QuerySource) => void; onCancel: () => void }): React.JSX.Element {
  const wb = useDoc((s) => s.workbook), [s, setS] = useState(source), [error, setError] = useState(''), [list, setList] = useState<Choice[] | null>(null), [tables, setTables] = useState<string[] | null>(null)
  const place = s.kind === 'web' ? s.url : 'path' in s ? s.path : ''
  const go = (work: () => Promise<void>) => void work().catch((e) => setError(errorText(e)))
  // What else the file has to choose from.
  useEffect(() => {
    if (s.kind !== 'file' && s.kind !== 'folder' && s.kind !== 'sqlite') return
    let live = true
    if (s.kind === 'sqlite') void got(dataApi()?.sqliteTables(crypto.randomUUID(), s.path)).then((t) => { if (live) setTables(t.map((x) => x.name)) }, (e) => { if (live) setError(errorText(e)) })
    else if (s.content.as !== 'csv') currentSession().choices(s).then((c) => { if (live) setList(c) }, () => { if (live) setList(null) })
    return () => { live = false }
  }, [place]) // eslint-disable-line react-hooks/exhaustive-deps
  const browse = () => go(async () => {
    const kind = s.kind === 'folder' ? 'folder' : s.kind === 'sqlite' ? 'sqlite' : 'content' in s && s.content.as === 'excel' ? 'workbook' : 'content' in s && s.content.as === 'json' ? 'json' : 'text'
    const path = await dataApi()?.pick(kind, place)
    if (!path) return
    await allow(wb, [s.kind === 'folder' ? folderSource(path) : fileSource(path)])
    setError('')
    setS((x) => ({ ...x, path } as QuerySource))
  })
  const ok = (): false => {
    go(async () => {
      if (s.kind === 'web') {
        const host = webHost(s.url)
        if (!host) throw new Error('Type an address that begins with http:// or https://.')
        if (source.kind !== 'web' || s.url !== source.url) await allow(wb, [webSource(s.url)!, `local:${host}`])
      }
      if (s.kind === 'workbook' && !s.ref.trim()) throw new Error('Type the name of a table, or a range such as Sheet1!A1:C20.')
      // The columns of JSON data are written into the definition, so that every refresh gives the same.
      onOk('content' in s && s.content.as === 'json' && !s.content.columns ? (await currentSession().first(s, true)).source : s)
    })
    return false
  }
  const content = 'content' in s ? s.content : null
  return (
    <Modal title="Source" width={480} onOk={ok} onCancel={() => { onCancel(); return false }}>
      {(s.kind === 'file' || s.kind === 'folder' || s.kind === 'sqlite') && <Field label={s.kind === 'folder' ? 'Folder:' : 'File:'}><span className="gd-row"><input readOnly className="gd-grow" value={s.path} title={s.path} /><button type="button" className="btn" onClick={browse}>Browse…</button></span></Field>}
      {s.kind === 'web' && <Field label="Address:"><input value={s.url} onChange={(e) => setS({ ...s, url: e.target.value.trim() })} /></Field>}
      {s.kind === 'folder' && <>
        <Field label="Files whose name fits, such as *.csv or sales*.xlsx:"><input value={s.pattern ?? ''} onChange={(e) => setS({ ...s, pattern: e.target.value || undefined })} /></Field>
        <Check label="Also files in folders below it" checked={!!s.deep} onChange={(v) => setS({ ...s, deep: v || undefined })} />
        <Check label="The first row of every file holds the headers" checked={!!s.headers} onChange={(v) => setS({ ...s, headers: v || undefined })} />
      </>}
      {s.kind === 'sqlite' && <Field label="Table or view:"><select value={s.table} onChange={(e) => setS({ ...s, table: e.target.value })}>{[...new Set([s.table, ...(tables ?? [])])].map((t) => <option key={t}>{t}</option>)}</select></Field>}
      {s.kind === 'workbook' && <Field label="Table, name or range of this workbook:"><input value={s.ref} spellCheck={false} onChange={(e) => setS({ ...s, ref: e.target.value })} /></Field>}
      {s.kind === 'query' && <Field label="Query:"><select value={s.id} onChange={(e) => setS({ ...s, id: e.target.value })}>{queries.map((q) => <option key={q.id} value={q.id}>{q.name}</option>)}</select></Field>}
      {content?.as === 'csv' && 'content' in s && <><CsvFields value={content.csv ?? {}} onChange={(csv) => setS({ ...s, content: { as: 'csv', csv } })} /><Check label="Quotation marks are ordinary characters" checked={!!content.csv?.noQuotes} onChange={(v) => setS({ ...s, content: { as: 'csv', csv: { ...content.csv, noQuotes: v || undefined } } })} /></>}
      {content && content.as !== 'csv' && list && list.length > 1 && 'content' in s && <Field label="What to take:"><select value={list.findIndex((c) => sameContent(c.content, content))} onChange={(e) => { const c = list[Number(e.target.value)]; if (c) setS({ ...s, content: c.content }) }}>{list.map((c, i) => <option key={i} value={i}>{c.label} ({c.detail})</option>)}</select></Field>}
      {content?.as === 'excel' && 'content' in s && content.item?.kind !== 'table' && content.item?.kind !== 'name' && <Field label="Only these cells (empty: everything), such as A3:F200:"><input value={content.range ?? ''} onChange={(e) => { const { range: _r, ...rest } = content; setS({ ...s, content: e.target.value.trim() ? { ...rest, range: e.target.value.trim() } : rest }) }} /></Field>}
      <Problem text={error} />
    </Modal>
  )
}
