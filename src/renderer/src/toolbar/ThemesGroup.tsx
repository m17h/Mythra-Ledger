/** Page Layout > Themes: whole themes, their colours and their fonts. */
import { useShallow } from 'zustand/react/shallow'
import { Palette, SwatchBook, Type } from 'lucide-react'
import { THEME_SLOTS, type ThemeColors, type WorkbookTheme } from '@core/model/theme'
import { BUILTIN_THEMES, COLOR_SETS, FONT_PAIRS } from '@core/model/themes'
import { run } from '../commands/registry'
import { useDoc } from '../state/doc'
import { AdaptiveGroup } from './AdaptiveRibbon'
import { useCustomThemes } from './customThemes'
import { GalleryButton } from './GalleryButton'
import { RStack } from './controls'

const sameColors = (a: ThemeColors, b: ThemeColors) => THEME_SLOTS.every((s) => a[s].toUpperCase() === b[s].toUpperCase())
const Strip = ({ colors }: { colors: ThemeColors }) => <span className="th-strip" aria-hidden="true">{THEME_SLOTS.slice(2, 10).map((s) => <i key={s} style={{ background: colors[s] }} />)}</span>

function ThemeCard({ theme }: { theme: WorkbookTheme }): React.JSX.Element {
  return (
    <span className="th-card" aria-hidden="true" style={{ background: theme.colors.lt1, color: theme.colors.dk2 }}>
      <b style={{ fontFamily: `"${theme.major}"` }}>Aa</b>
      <span>{THEME_SLOTS.slice(4, 10).map((s) => <i key={s} style={{ background: theme.colors[s] }} />)}</span>
    </span>
  )
}

export function ThemesGroup(): React.JSX.Element {
  const theme = useDoc((s) => s.workbook.theme)
  const custom = useCustomThemes(useShallow((s) => ({ colors: s.colors, fonts: s.fonts })))
  const colorRow = (pick: (run: () => void) => void, set: { name: string; colors: ThemeColors }) => {
    const on = sameColors(set.colors, theme.colors)
    return <button key={set.name} data-choice className="gl-row" aria-pressed={on} onClick={() => pick(() => run('theme.colors', set))}><Strip colors={set.colors} />{set.name}</button>
  }
  const fontRow = (pick: (run: () => void) => void, f: { name: string; major: string; minor: string }) => (
    <button key={f.name} data-choice className="gl-row gl-font" aria-pressed={f.major === theme.major && f.minor === theme.minor} onClick={() => pick(() => run('theme.fonts', f))}>
      <span className="gl-aa" style={{ fontFamily: `"${f.major}"` }}>Aa</span>
      <span><b>{f.name}</b><small style={{ fontFamily: `"${f.major}"` }}>{f.major}</small><small style={{ fontFamily: `"${f.minor}"` }}>{f.minor}</small></span>
    </button>
  )
  return (
    <AdaptiveGroup label="Themes" icon={Palette} compact>
      <GalleryButton icon={Palette} label="Themes" large columns={4}>
        {(pick) => (
          <>
            <div className="gl-title">Office</div>
            <div className="th-grid">
              {BUILTIN_THEMES.map((t) => (
                <button key={t.name} data-choice className="gl-item" aria-pressed={sameColors(t.colors, theme.colors) && t.major === theme.major && t.minor === theme.minor} title={t.name} onClick={() => pick(() => run('theme.set', t))}>
                  <ThemeCard theme={t} /><span className="gl-name">{t.name}</span>
                </button>
              ))}
            </div>
          </>
        )}
      </GalleryButton>
      <RStack>
        <GalleryButton icon={SwatchBook} label="Colors">
          {(pick) => (
            <>
              {custom.colors.length > 0 && <><div className="gl-title">Custom</div>{custom.colors.map((c) => colorRow(pick, c))}</>}
              <div className="gl-title">Office</div>
              {COLOR_SETS.map((c) => colorRow(pick, c))}
              <button data-choice className="gl-row gl-more" onClick={() => pick(() => run('theme.customizeColors'))}>Customize Colors…</button>
            </>
          )}
        </GalleryButton>
        <GalleryButton icon={Type} label="Fonts">
          {(pick) => (
            <>
              {custom.fonts.length > 0 && <><div className="gl-title">Custom</div>{custom.fonts.map((f) => fontRow(pick, f))}</>}
              <div className="gl-title">Office</div>
              {FONT_PAIRS.map((f) => fontRow(pick, f))}
              <button data-choice className="gl-row gl-more" onClick={() => pick(() => run('theme.customizeFonts'))}>Customize Fonts…</button>
            </>
          )}
        </GalleryButton>
      </RStack>
    </AdaptiveGroup>
  )
}
