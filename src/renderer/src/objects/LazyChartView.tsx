import { lazy, Suspense } from 'react'
import type { ChartViewProps } from './ChartView'
const View = lazy(() => import('./ChartView').then(m => ({ default: m.ChartView })))
export function ChartView(props: ChartViewProps): React.JSX.Element {
  return <Suspense fallback={<div role="status" style={{ width: props.pxWidth ?? props.width, height: props.pxHeight ?? props.height }}>Loading chart…</div>}><View {...props} /></Suspense>
}
