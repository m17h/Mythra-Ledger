/** Format Cells > Fill: background, pattern and pattern colour, and two-colour gradients (Fill Effects). */
import { useState } from 'react'
import type { FillStyle, GradientFill } from '@core/model/types'
import { resolveStyle, themeRef } from '@core/model/theme'
import { useDoc } from '../state/doc'
import { paintOf, paintSvg, PATTERN_NAMES } from '../grid/fills'
import { ColorField, ColorPalette } from '../toolbar/ColorPalette'
import { Field } from './Modal'
import { GRADIENT_SHADINGS, gradientVariants, readGradient, type Shading } from './gradients'

/** A fill as cells show it. */
export function FillSample({ fill, width, height }: { fill: FillStyle | undefined; width: number; height: number }): React.JSX.Element {
  const theme = useDoc((s) => s.workbook.theme)
  const paint = paintOf(resolveStyle({ fill }, theme).fill, '#000000')
  const size = { width, height }
  if (!paint || typeof paint === 'string') return <span className="fill-sample" style={{ ...size, background: paint ?? '#ffffff' }} />
  return <img className="fill-sample" alt="" style={{ ...size, background: '#ffffff' }} src={`data:image/svg+xml,${encodeURIComponent(paintSvg(paint, width, height))}`} />
}

/** Every part of a fill spelled out, so that it replaces what a cell has instead of adding to it. */
const whole = (f: FillStyle | undefined): FillStyle | undefined => f && { color: f.color, pattern: f.pattern, patternColor: f.patternColor, gradient: f.gradient }

export function FillTab({ fill, onChange }: { fill: FillStyle | undefined; onChange: (f: FillStyle | undefined) => void }): React.JSX.Element {
  const [effects, setEffects] = useState(!!fill?.gradient)
  const pattern = !fill || fill.gradient || !fill.pattern || fill.pattern === 'none' ? 'solid' : fill.pattern
  const lined = pattern !== 'solid'
  const back = fill?.gradient ? undefined : lined ? fill?.patternColor : fill?.color
  const lines = lined ? fill?.color : undefined
  const put = (b: string | undefined, p: string, l: string | undefined) => onChange(p === 'solid' ? (b ? whole({ color: b }) : undefined) : whole({ pattern: p, color: l, patternColor: b }))
  return (
    <div className="fc-fill">
      <div>
        <div className="field-label">Background color:</div>
        <ColorPalette noneLabel="No Color" value={back} onPick={(c) => { setEffects(false); put(c, pattern, lines) }} />
      </div>
      <div className="fc-fill-right">
        <Field label="Pattern style:">
          <select value={pattern} onChange={(e) => { setEffects(false); put(back, e.target.value, lines) }}>
            {PATTERN_NAMES.map(([id, label]) => <option key={id} value={id}>{label}</option>)}
          </select>
        </Field>
        <div className="field">
          <span className="field-label">Pattern color:</span>
          <ColorField label="Pattern color" value={lines} noneLabel="Automatic" disabled={!lined} onChange={(c) => put(back, pattern, c)} />
        </div>
        <button type="button" className="btn" aria-expanded={effects} onClick={() => { setEffects((x) => !x); if (!effects && !fill?.gradient) onChange(whole({ gradient: gradientVariants('horizontal', themeRef('lt1'), back ?? themeRef('accent1'))[0] })) }}>Fill Effects…</button>
        {effects && fill?.gradient && <GradientEditor gradient={fill.gradient} onChange={(g) => onChange(whole({ gradient: g }))} />}
        <fieldset className="box">
          <legend>Sample</legend>
          <FillSample fill={fill} width={210} height={48} />
        </fieldset>
      </div>
    </div>
  )
}

function GradientEditor({ gradient, onChange }: { gradient: GradientFill; onChange: (g: GradientFill) => void }): React.JSX.Element {
  const { shading, from, to, known } = readGradient(gradient)
  const same = JSON.stringify(gradient)
  const pick = (s: Shading, a: string, b: string, variant: number) => { const all = gradientVariants(s, a, b); onChange(all[Math.min(variant, all.length - 1)]) }
  const at = Math.max(0, gradientVariants(shading, from, to).findIndex((g) => JSON.stringify(g) === same))
  return (
    <fieldset className="box fc-gradient">
      <legend>Fill Effects: two colors</legend>
      <div className="grid2">
        <div className="field"><span className="field-label">Color 1:</span><ColorField label="Color 1" value={from} onChange={(c) => c && pick(shading, c, to, at)} /></div>
        <div className="field"><span className="field-label">Color 2:</span><ColorField label="Color 2" value={to} onChange={(c) => c && pick(shading, from, c, at)} /></div>
      </div>
      <Field label="Shading style:">
        <select value={known ? shading : 'custom'} onChange={(e) => pick(e.target.value as Shading, from, to, 0)}>
          {!known && <option value="custom">Custom (from the file)</option>}
          {GRADIENT_SHADINGS.map(([id, label]) => <option key={id} value={id}>{label}</option>)}
        </select>
      </Field>
      <div className="fc-variants" role="group" aria-label="Variants">
        {gradientVariants(shading, from, to).map((g, i) => (
          <button key={i} type="button" aria-label={`Variant ${i + 1}`} aria-pressed={JSON.stringify(g) === same} onClick={() => onChange(g)}><FillSample fill={{ gradient: g }} width={44} height={32} /></button>
        ))}
      </div>
    </fieldset>
  )
}
