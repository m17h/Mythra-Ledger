/** The window of Get Data. It stays open under message and password dialogs, so it is not one of them. */
import { lazy, Suspense } from 'react'
import { DialogClosingContext, Modal } from '../dialogs/Modal'
import { MOTION, usePresentValue } from '../motion/presence'
import { useGetData } from './getData'
import './getData.css'

const Editor = lazy(() => import('./QueryEditor').then((m) => ({ default: m.QueryEditor })))
const Choose = lazy(() => import('./Navigator').then((m) => ({ default: m.Navigator })))
const ids = new WeakMap<object, number>()
let seq = 0

export function GetDataWindow(): React.JSX.Element | null {
  const { value: v, closing } = usePresentValue(useGetData((s) => s.view), MOTION.fast)
  if (!v) return null
  if (!ids.has(v)) ids.set(v, ++seq)
  return (
    <DialogClosingContext.Provider value={closing}>
      <div data-under-dialogs={closing ? undefined : ''}>
        <Suspense fallback={<Modal title="Get Data"><p role="status">Loading…</p></Modal>}>{v.kind === 'editor' ? <Editor key={ids.get(v)} draft={v.draft} ask={v.ask} /> : <Choose key={ids.get(v)} source={v.source} name={v.name} />}</Suspense>
      </div>
    </DialogClosingContext.Provider>
  )
}
