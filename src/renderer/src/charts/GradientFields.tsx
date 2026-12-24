/** The fields of a gradient in the Format panes of charts and shapes. */
import type { ChartColor, Gradient, GradientStop } from '@core/charts/types'
import { Choice, ColorField, NumberField, Slider } from './fields'

const percent = (v: number | undefined) => Math.round((v ?? 0) * 100)

/** From a light tint of the colour at the top down to the colour. */
export const newGradient = (color: ChartColor): Gradient => ({ stops: [{ at: 0, color: `${color.split(' ')[0]} lumMod:5000 lumOff:95000` }, { at: 1, color }], angle: 90 })

export function GradientFields({ gradient, onChange }: { gradient: Gradient; onChange: (g: Gradient) => void }): React.JSX.Element {
  const stops = [...gradient.stops].sort((a, b) => a.at - b.at)
  const set = (g: Partial<Gradient>) => onChange(Object.fromEntries(Object.entries({ ...gradient, ...g }).filter(([, v]) => v !== undefined)) as unknown as Gradient)
  const stop = (i: number, p: Partial<GradientStop>) => set({ stops: stops.map((s, k) => (k === i ? { ...s, ...p } : s)) })
  return (
    <>
      <Choice label="Type" value={gradient.path ?? 'linear'} options={[['linear', 'Linear'], ['circle', 'Radial'], ['rect', 'Rectangular'], ['shape', 'Path']]} onPick={(v) => set(v === 'linear' ? { path: undefined, center: undefined, angle: 90 } : { path: v, angle: undefined })} />
      {!gradient.path && <NumberField label="Angle" unit="°" min={0} max={359.9} value={gradient.angle ?? 0} onCommit={(angle) => set({ angle: angle ?? 0 })} />}
      {stops.map((s, i) => (
        <div key={i} className="cf-stop">
          <ColorField label={`Stop ${i + 1}`} value={s.color} auto={false} onPick={(c) => c && stop(i, { color: c })} />
          <NumberField label="Position" unit="%" min={0} max={100} value={percent(s.at)} onCommit={(v) => v !== undefined && stop(i, { at: v / 100 })} />
          <Slider label="Transparency" min={0} max={100} value={percent(s.transparency)} onCommit={(v) => stop(i, { transparency: v ? v / 100 : undefined })} />
        </div>
      ))}
      <div className="cf-buttons">
        <button className="btn" disabled={stops.length >= 10} onClick={() => { const a = stops[stops.length - 2] ?? stops[0], b = stops[stops.length - 1]; set({ stops: [...stops, { ...b, at: Math.round(((a.at + b.at) / 2) * 100) / 100 }] }) }}>Add Stop</button>
        <button className="btn" disabled={stops.length <= 2} onClick={() => set({ stops: stops.slice(0, -1) })}>Remove Stop</button>
      </div>
    </>
  )
}
