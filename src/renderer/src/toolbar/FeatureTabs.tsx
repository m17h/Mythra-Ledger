/**
 * Page Layout and Review ribbon tabs (Excel's groups). Kept apart from Ribbon.tsx, which mounts them.
 */
import { useShallow } from 'zustand/react/shallow'
import { selectedSheet } from '../state/selectors'
import { BookLock, ChevronDown, ChevronUp, FileText, Grid2x2Plus, Lock, LockKeyholeOpen, MessageSquare, MessageSquarePlus, MessageSquareX, MessagesSquare, PanelTop, Printer, Ruler, ScanLine, SeparatorHorizontal, SpellCheck2, StickyNote, Table2, Unlock, Maximize } from 'lucide-react'
import { MARGIN_PRESETS, PAPERS, marginPresetOf, paperOf } from '@core/print/paper'
import { isFitToPage } from '@core/print/pagination'
import { isThread } from '@core/comments'
import { hereNow, useComments } from '../comments/state'
import { useDoc } from '../state/doc'
import { useUi, type MenuItem } from '../state/ui'
import { run } from '../commands/registry'
import { RButton, RCombo, RDropdown, RRow, RStack } from './controls'
import { AdaptiveGroup as RGroup } from './AdaptiveRibbon'
import { focusGrid } from '../grid/controller'
import { ThemesGroup } from './ThemesGroup'

const m = (label: string, command: string, arg?: unknown, extra: Partial<MenuItem> = {}): MenuItem => ({ label, command, arg, ...extra })
const inches = (n: number) => `${n.toFixed(2).replace(/\.?0+$/, '')}"`

const PAGES = ['Automatic', '1 page', '2 pages', '3 pages', '4 pages', '5 pages', '6 pages', '7 pages', '8 pages', '9 pages']
const pagesLabel = (n: number | undefined) => (!n ? 'Automatic' : n === 1 ? '1 page' : `${n} pages`)

export function PageLayoutTab(): React.JSX.Element {
  const props = useDoc(useShallow((s) => {
    const p = selectedSheet(s).props
    return { print: p.print, showGridlines: p.showGridlines, showHeaders: p.showHeaders }
  }))
  const showPageBreaks = useUi((s) => s.showPageBreaks)
  const p = props.print
  const preset = marginPresetOf(p)
  const fit = isFitToPage(p)
  const check = (label: string, on: boolean, command: string) => (
    <label className="rb-check"><input type="checkbox" checked={on} onChange={() => { run(command); focusGrid() }} /> {label}</label>
  )
  const marginsMenu = (): MenuItem[] => [
    ...MARGIN_PRESETS.map((x) => m(`${x.label}   Top ${inches(x.margins.top)} Bottom ${inches(x.margins.bottom)} Left ${inches(x.margins.left)} Right ${inches(x.margins.right)}`, 'layout.margins', x.id, { checked: preset === x.id })),
    { separator: true },
    m('Custom Margins…', 'layout.margins', 'custom', { checked: preset === 'custom' })
  ]
  const orientationMenu = (): MenuItem[] => [m('Portrait', 'layout.orientation', 'portrait', { checked: p?.orientation !== 'landscape' }), m('Landscape', 'layout.orientation', 'landscape', { checked: p?.orientation === 'landscape' })]
  const sizeMenu = (): MenuItem[] => [
    ...PAPERS.map((x) => m(`${x.name}   ${x.detail}`, 'layout.size', x.code, { checked: paperOf(p).code === x.code })),
    { separator: true },
    m('More Paper Sizes…', 'layout.pageSetup', 'page')
  ]
  const areaMenu = (): MenuItem[] => [m('Set Print Area', 'layout.setPrintArea'), m('Add to Print Area', 'layout.addToPrintArea'), m('Clear Print Area', 'layout.clearPrintArea')]
  const breaksMenu = (): MenuItem[] => [m('Insert Page Break', 'layout.insertPageBreak'), m('Remove Page Break', 'layout.removePageBreak'), m('Reset All Page Breaks', 'layout.resetPageBreaks'), { separator: true }, m('Page Break Preview', 'view.pageBreaks', undefined, { checked: showPageBreaks })]
  const pagesMenu = (command: string, current: number | undefined): MenuItem[] => PAGES.map((label, i) => m(label, command, i === 0 ? 'auto' : i, { checked: fit ? (current || 0) === i : i === 0 })).concat([{ separator: true }, m('More Pages…', 'layout.pageSetup', 'page')])
  const scale = fit ? '' : `${p?.scale ?? 100}%`
  return (
    <>
      <ThemesGroup />
      <RGroup label="Page Setup" icon={FileText} compact>
        <RDropdown icon={Ruler} label="Margins" large items={marginsMenu} />
        <RDropdown icon={PanelTop} label="Orientation" large items={orientationMenu} />
        <RDropdown icon={FileText} label="Size" large items={sizeMenu} />
        <RDropdown icon={ScanLine} label="Print Area" large items={areaMenu} />
        <RDropdown icon={SeparatorHorizontal} label="Breaks" large items={breaksMenu} />
        <RButton icon={Table2} label="Print Titles" command="layout.printTitles" large />
        <RButton icon={Printer} label="Page Setup" command="layout.pageSetup" large />
      </RGroup>
      <RGroup label="Scale to Fit" icon={Maximize}>
        <RStack>
          <RRow><span className="rb-field-label">Width:</span><RDropdown label={pagesLabel(fit ? p?.fitToWidth : 0)} title="Width" showLabel items={() => pagesMenu('layout.scaleWidth', p?.fitToWidth)} /></RRow>
          <RRow><span className="rb-field-label">Height:</span><RDropdown label={pagesLabel(fit ? p?.fitToHeight : 0)} title="Height" showLabel items={() => pagesMenu('layout.scaleHeight', p?.fitToHeight)} /></RRow>
          <RRow><span className="rb-field-label">Scale:</span><RCombo label="Scale" width={64} value={scale} options={['10%', '25%', '50%', '75%', '100%', '125%', '150%', '200%', '400%']} onCommit={(v) => run('layout.scale', parseFloat(v))} /></RRow>
        </RStack>
      </RGroup>
      <RGroup label="Sheet Options" icon={Grid2x2Plus}>
        <RStack>
          <span className="rb-field-label rb-col-head">Gridlines</span>
          {check('View', props.showGridlines, 'view.toggleGridlines')}
          {check('Print', !!p?.gridlines, 'layout.printGridlines')}
        </RStack>
        <RStack>
          <span className="rb-field-label rb-col-head">Headings</span>
          {check('View', props.showHeaders, 'view.toggleHeaders')}
          {check('Print', !!p?.headings, 'layout.printHeadings')}
        </RStack>
      </RGroup>
    </>
  )
}

const notesMenu = (on: 'comment' | 'note' | null): MenuItem[] => [
  m(on === 'note' ? 'Edit Note' : 'New Note', 'notes.edit', undefined, { shortcut: 'Shift+F2' }), m('Delete Note', 'notes.delete'),
  { separator: true }, m('Previous Note', 'notes.prev'), m('Next Note', 'notes.next'),
  { separator: true }, m('Show/Hide Note', 'notes.toggle'), m('Show All Notes', 'notes.showAll', undefined, { checked: useComments.getState().allNotes }),
  { separator: true }, m('Convert to Comments', 'notes.convertAll')
]

export function ReviewTab(): React.JSX.Element {
  const { on, done, prot, bookProt } = useDoc(useShallow((s) => {
    const { comment } = hereNow()
    return { on: !comment ? null : isThread(comment) ? 'comment' as const : 'note' as const, done: !!comment?.done, prot: !!selectedSheet(s).props.protection?.enabled, bookProt: !!s.workbook.props.protection?.structure }
  }))
  const pane = useComments((s) => s.pane)
  return (
    <>
      <RGroup label="Proofing" icon={SpellCheck2}>
        <RButton icon={SpellCheck2} label="Spelling" command="review.spelling" large />
      </RGroup>
      <RGroup label="Comments" icon={MessageSquare}>
        <RButton icon={MessageSquarePlus} label={on === 'comment' && !done ? 'Reply' : 'New Comment'} command="comments.new" large />
        <RButton icon={MessageSquareX} label="Delete" command="comments.delete" large />
        <RStack>
          <RButton icon={ChevronUp} label="Previous Comment" command="comments.prev" showLabel />
          <RButton icon={ChevronDown} label="Next Comment" command="comments.next" showLabel />
        </RStack>
        <RButton icon={MessagesSquare} label="Show Comments" command="comments.pane" active={pane} large />
      </RGroup>
      <RGroup label="Notes" icon={StickyNote}>
        <RDropdown icon={StickyNote} label="Notes" large items={() => notesMenu(on)} />
      </RGroup>
      <RGroup label="Protect" icon={Lock}>
        <RButton icon={prot ? Unlock : Lock} label={prot ? 'Unprotect Sheet' : 'Protect Sheet'} command="review.protectSheet" active={prot} large />
        <RButton icon={BookLock} label={bookProt ? 'Unprotect Workbook' : 'Protect Workbook'} command="review.protectWorkbook" active={bookProt} large />
        <RButton icon={LockKeyholeOpen} label="Allow Edit Ranges" command="review.editRanges" large />
      </RGroup>
    </>
  )
}
