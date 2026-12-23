/** The small font toolbar beside text selected with the mouse in the cell editor. */
import { Baseline, Bold, Italic, Strikethrough, Underline } from 'lucide-react'
import { useShallow } from 'zustand/react/shallow'
import { run } from '../commands/registry'
import { useDoc } from '../state/doc'
import { useUi } from '../state/ui'
import { RButton, RColor, RCombo } from '../toolbar/controls'
import { familyOf, FONT_SIZES, fontLabel, fontOptions } from '../toolbar/fonts'
import { editingFont } from './editState'

export function MiniToolbar({ x, y }: { x: number; y: number }): React.JSX.Element | null {
  const f = useUi(useShallow((s) => editingFont(s.editing)))
  const { theme, base } = useDoc(useShallow((s) => ({ theme: s.workbook.theme, base: s.workbook.props.defaultFont })))
  if (!f) return null
  return (
    <div className="mini-toolbar" role="toolbar" aria-label="Text formatting" style={{ left: x, top: y }} onPointerDown={(e) => e.stopPropagation()}>
      <RCombo label="Font" width={112} value={fontLabel(f, theme, base.name)} options={fontOptions(theme)} family={familyOf} onCommit={(v) => run('format.fontName', v)} />
      <RCombo label="Font Size" width={48} value={String(f.size ?? base.size)} options={FONT_SIZES} onCommit={(v) => run('format.fontSize', v)} />
      <RButton label="Increase Font Size" command="format.fontGrow"><span className="rb-text-icon">A<sup>▲</sup></span></RButton>
      <RButton label="Decrease Font Size" command="format.fontShrink"><span className="rb-text-icon small">A<sup>▼</sup></span></RButton>
      <RButton icon={Bold} label="Bold" command="format.bold" active={!!f.bold} />
      <RButton icon={Italic} label="Italic" command="format.italic" active={!!f.italic} />
      <RButton icon={Underline} label="Underline" command="format.underline" active={!!f.underline} />
      <RButton icon={Strikethrough} label="Strikethrough" command="format.strike" active={!!f.strike} />
      <RColor icon={Baseline} label="Font Color" command="format.fontColor" initial="#FF0000" noneLabel="Automatic" value={f.color} />
    </div>
  )
}
