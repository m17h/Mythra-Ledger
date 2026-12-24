import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import { App } from './App'
import { followContents } from './grid/autofit'
import './styles/app.css'
import './styles/motion.css'

followContents()

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <App />
  </StrictMode>
)

// Opt-in isolation diagnostic for dev/built/packaged smoke harnesses.
if (new URLSearchParams(location.search).has('worker-smoke')) {
  void import('./workers/smoke').then(m => m.runWorkerSmoke()).then(
    result => console.info('cellar:worker-smoke', JSON.stringify(result)),
    error => console.error('cellar:worker-smoke', String(error))
  )
}

// Opt-in end-to-end harness hooks (bench/dochost): read-only access to the doc store and the
// command registry, so scenarios can check results in both document modes.
if (new URLSearchParams(location.search).has('harness')) {
  void Promise.all([import('./state/doc'), import('./commands/registry'), import('./state/ui')]).then(([doc, reg, ui]) => {
    ;(globalThis as { __cellarHarness?: unknown }).__cellarHarness = { useDoc: doc.useDoc, run: reg.run, useUi: ui.useUi }
  })
}
