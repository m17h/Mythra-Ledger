/** Home > Cell Styles: the gallery of named styles, with a menu on each for changing it. */
import { useShallow } from 'zustand/react/shallow'
import { Paintbrush } from 'lucide-react'
import type { NamedStyle } from '@core/model/types'
import { isNormal, styleGallery } from '@core/model/cellStyles'
import { cssFamily, resolveStyle } from '@core/model/theme'
import { run } from '../commands/registry'
import { useDoc } from '../state/doc'
import { selectedSheet } from '../state/selectors'
import { openMenu } from '../menus/menus'
import { mainColor } from '../grid/fills'
import type { MenuItem } from '../state/ui'
import { GalleryButton } from './GalleryButton'

const width = { thin: 1, hair: 1, dotted: 1, dashed: 1, dashDot: 1, dashDotDot: 1, medium: 2, mediumDashed: 2, mediumDashDot: 2, mediumDashDotDot: 2, slantDashDot: 2, thick: 3, double: 3 } as const

/** How a style looks, on the white of a sheet as in the file. */
export function styleCss(s: NamedStyle, theme: Parameters<typeof resolveStyle>[1]): React.CSSProperties {
  const { font: f = {}, fill, border: b = {} } = resolveStyle(s.style, theme)
  const edge = (e: { style: keyof typeof width; color?: string } | undefined) => e && `${width[e.style]}px ${e.style === 'double' ? 'double' : 'solid'} ${e.color ?? '#000000'}`
  return {
    background: mainColor(fill) ?? '#ffffff', color: f.color ?? '#000000', fontFamily: f.name && cssFamily(f.name), fontSize: f.size ? Math.min(17, f.size * 1.1) : undefined,
    fontWeight: f.bold ? 700 : undefined, fontStyle: f.italic ? 'italic' : undefined, textDecoration: [f.underline && 'underline', f.strike && 'line-through'].filter(Boolean).join(' ') || undefined,
    borderTop: edge(b.top), borderBottom: edge(b.bottom), borderLeft: edge(b.left), borderRight: edge(b.right)
  }
}

export function CellStylesButton(): React.JSX.Element {
  const { props, theme, current } = useDoc(useShallow((s) => {
    const a = s.selection.active
    return { props: s.workbook.props, theme: s.workbook.theme, current: s.workbook.styles.get(selectedSheet(s).styleIdAt(a.row, a.col)).named }
  }))
  const menu = (s: NamedStyle): MenuItem[] => [
    { label: 'Apply', command: 'style.apply', arg: s.name },
    { label: 'Modify…', command: 'style.modify', arg: s.name },
    { label: 'Duplicate…', command: 'style.duplicate', arg: s.name },
    { label: 'Delete', command: 'style.delete', arg: s.name, disabled: isNormal(s) }
  ]
  return (
    <GalleryButton icon={Paintbrush} label="Cell Styles" columns={6}>
      {(pick) => (
        <>
          {styleGallery(props).map((g) => (
            <div key={g.label}>
              <div className="gl-title">{g.label}</div>
              <div className="cs-grid">
                {g.styles.map((s) => (
                  <button key={s.name} data-choice className="cs-item" title={`${s.name} (right-click to modify, duplicate or delete)`} aria-label={s.name} aria-pressed={(current ?? 'Normal').toLowerCase() === s.name.toLowerCase()}
                    onClick={() => pick(() => run('style.apply', s.name))}
                    onContextMenu={(e) => { e.preventDefault(); openMenu(e.clientX, e.clientY, menu(s)) }}>
                    <span style={styleCss(s, theme)}>{s.name}</span>
                  </button>
                ))}
              </div>
            </div>
          ))}
          <button data-choice className="gl-row gl-more" onClick={() => pick(() => run('style.new'))}>New Cell Style…</button>
          <button data-choice className="gl-row" onClick={() => pick(() => run('style.merge'))}>Merge Styles…</button>
        </>
      )}
    </GalleryButton>
  )
}
