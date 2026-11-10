/**
 * Ribbon-style toolbar: Home / Insert / Formulas / Data / View.
 */
import { useLayoutEffect, useRef, useState } from 'react'
import {
  AlignCenter, AlignLeft, AlignRight, AlignVerticalJustifyCenter, AlignVerticalJustifyEnd, AlignVerticalJustifyStart,
  ArrowDownAZ, ArrowDownZA, Baseline, Bold, Calculator, ChartColumn, ClipboardPaste, Columns3, Copy, DollarSign, Eraser,
  Eye, FilePlus, Filter, FolderOpen, FunnelX, Grid3x3, Highlighter, IndentDecrease, IndentIncrease, Italic, Link,
  ListFilter, MessageSquare, PaintBucket, Paintbrush, Percent, Plus, Redo2, RefreshCw, Rows3, Save, Scissors,
  Search, ShieldCheck, Sigma, Snowflake, SquareFunction, Strikethrough, Table, TableCellsMerge, Tags, Trash2, Underline,
  Undo2, WrapText, ZoomIn, ZoomOut, Lock, Hash, ChevronLeft, ChevronRight
} from 'lucide-react'
import { useDoc } from '../state/doc'
import { useUi, type MenuItem } from '../state/ui'
import { run } from '../commands/registry'
import { FORMAT_PRESETS, presetFor } from '../format/numfmt'
import { RButton, RColor, RCombo, RDropdown, RGroup, RRow, RSplit, RStack } from './controls'
import { focusGrid } from '../grid/controller'
import { ClaudeLogo } from '../claude/ClaudeLogo'

const FONTS = ['Calibri', 'Aptos', 'Arial', 'Arial Black', 'Cambria', 'Candara', 'Comic Sans MS', 'Consolas', 'Courier New', 'Georgia', 'Helvetica', 'Segoe UI', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana']
const SIZES = ['8', '9', '10', '11', '12', '14', '16', '18', '20', '22', '24', '26', '28', '36', '48', '72']

const fileCmd = (id: string) => window.dispatchEvent(new CustomEvent('cellar:command', { detail: id }))

const m = (label: string, command: string, arg?: unknown, extra: Partial<MenuItem> = {}): MenuItem => ({ label, command, arg, ...extra })
const sep: MenuItem = { separator: true }

function bordersMenu(): MenuItem[] {
  return [
    m('Bottom Border', 'format.borders', 'bottom'),
    m('Top Border', 'format.borders', 'top'),
    m('Left Border', 'format.borders', 'left'),
    m('Right Border', 'format.borders', 'right'),
    sep,
    m('No Border', 'format.borders', 'none'),
    m('All Borders', 'format.borders', 'all'),
    m('Outside Borders', 'format.borders', 'outside'),
    m('Thick Outside Borders', 'format.borders', 'thickOutside'),
    m('Inside Borders', 'format.borders', 'inside'),
    sep,
    m('Bottom Double Border', 'format.borders', 'doubleBottom'),
    m('Thick Bottom Border', 'format.borders', 'thickBottom'),
    m('Top and Bottom Border', 'format.borders', 'topBottom'),
    m('Top and Thick Bottom Border', 'format.borders', 'topThickBottom'),
    m('Top and Double Bottom Border', 'format.borders', 'topDoubleBottom'),
    sep,
    {
      label: 'Line Style',
      submenu: (['thin', 'medium', 'thick', 'dashed', 'dotted', 'double', 'hair'] as const).map((s) => m(s[0].toUpperCase() + s.slice(1), 'format.borders', { preset: 'outside', style: s }))
    },
    m('More Borders…', 'format.cells', 'border')
  ]
}

function mergeMenu(): MenuItem[] {
  return [m('Merge & Center', 'format.merge', 'center'), m('Merge Across', 'format.merge', 'across'), m('Merge Cells', 'format.merge', 'merge'), m('Unmerge Cells', 'format.unmerge')]
}

function clearMenu(): MenuItem[] {
  return [m('Clear All', 'edit.clearAll'), m('Clear Formats', 'edit.clearFormats'), m('Clear Contents', 'edit.clearContents', undefined, { shortcut: 'Delete' }), m('Clear Comments', 'edit.clearComments'), m('Clear Hyperlinks', 'edit.clearHyperlinks')]
}

function autosumMenu(): MenuItem[] {
  return [m('Sum', 'formulas.autosum', 'SUM'), m('Average', 'formulas.autosum', 'AVERAGE'), m('Count Numbers', 'formulas.autosum', 'COUNT'), m('Max', 'formulas.autosum', 'MAX'), m('Min', 'formulas.autosum', 'MIN'), sep, m('More Functions…', 'insert.function')]
}

function cfMenu(): MenuItem[] {
  return [
    {
      label: 'Highlight Cells Rules',
      submenu: [
        m('Greater Than…', 'format.conditional', 'greaterThan'),
        m('Less Than…', 'format.conditional', 'lessThan'),
        m('Between…', 'format.conditional', 'between'),
        m('Equal To…', 'format.conditional', 'equal'),
        m('Text that Contains…', 'format.conditional', 'containsText'),
        m('Duplicate Values…', 'format.conditional', 'duplicateValues')
      ]
    },
    {
      label: 'Top/Bottom Rules',
      submenu: [m('Top 10 Items…', 'format.conditional', 'top10'), m('Bottom 10 Items…', 'format.conditional', 'bottom10'), m('Above Average…', 'format.conditional', 'aboveAverage'), m('Below Average…', 'format.conditional', 'belowAverage')]
    },
    m('Data Bars', 'format.conditional', 'dataBar'),
    m('Color Scales', 'format.conditional', 'colorScale'),
    m('Icon Sets', 'format.conditional', 'iconSet'),
    sep,
    m('New Rule…', 'format.conditional', 'new'),
    { label: 'Clear Rules', submenu: [m('Clear Rules from Selected Cells', 'format.clearConditional'), m('Clear Rules from Entire Sheet', 'format.clearConditional', 'sheet')] },
    m('Manage Rules…', 'format.conditional', 'manage')
  ]
}

function cellStylesMenu(): MenuItem[] {
  const st = (label: string, style: object) => m(label, 'format.styleSet', style)
  return [
    st('Normal', { font: { bold: undefined, italic: undefined, color: undefined }, fill: undefined }),
    st('Good', { font: { color: '#006100' }, fill: { color: '#C6EFCE' } }),
    st('Bad', { font: { color: '#9C0006' }, fill: { color: '#FFC7CE' } }),
    st('Neutral', { font: { color: '#9C5700' }, fill: { color: '#FFEB9C' } }),
    sep,
    st('Title', { font: { size: 18, bold: true, color: '#44546A' } }),
    st('Heading 1', { font: { size: 15, bold: true, color: '#44546A' }, border: { bottom: { style: 'thick', color: '#4472C4' } } }),
    st('Heading 2', { font: { size: 13, bold: true, color: '#44546A' }, border: { bottom: { style: 'thick', color: '#A9C4EB' } } }),
    st('Total', { font: { bold: true }, border: { top: { style: 'thin', color: '#4472C4' }, bottom: { style: 'double', color: '#4472C4' } } }),
    st('Note', { fill: { color: '#FFFFCC' }, border: { top: { style: 'thin', color: '#B2B2B2' }, bottom: { style: 'thin', color: '#B2B2B2' }, left: { style: 'thin', color: '#B2B2B2' }, right: { style: 'thin', color: '#B2B2B2' } } })
  ]
}

function insertMenu(): MenuItem[] {
  return [m('Insert Cells…', 'insert.cells'), m('Insert Sheet Rows', 'insert.rowsAbove'), m('Insert Sheet Columns', 'insert.colsLeft'), m('Insert Sheet', 'insert.sheet')]
}

function deleteMenu(): MenuItem[] {
  return [m('Delete Cells…', 'delete.cells'), m('Delete Sheet Rows', 'delete.rows'), m('Delete Sheet Columns', 'delete.cols'), m('Delete Sheet', 'delete.sheet')]
}

function formatMenu(): MenuItem[] {
  return [
    m('Row Height…', 'format.rowHeight'),
    m('AutoFit Row Height', 'format.autofitRows'),
    m('Column Width…', 'format.colWidth'),
    m('AutoFit Column Width', 'format.autofitCols'),
    sep,
    {
      label: 'Hide & Unhide',
      submenu: [m('Hide Rows', 'format.hideRows'), m('Hide Columns', 'format.hideCols'), m('Hide Sheet', 'sheet.hide'), sep, m('Unhide Rows', 'format.unhideRows'), m('Unhide Columns', 'format.unhideCols'), m('Unhide Sheet…', 'sheet.unhide')]
    },
    sep,
    m('Rename Sheet', 'sheet.rename'),
    m('Duplicate Sheet', 'sheet.duplicate'),
    m('Protect Sheet', 'sheet.protect'),
    sep,
    m('Format Cells…', 'format.cells')
  ]
}

function freezeMenu(): MenuItem[] {
  return [m('Freeze Panes', 'view.freezePanes'), m('Freeze Top Row', 'view.freezeTopRow'), m('Freeze First Column', 'view.freezeFirstCol'), m('Unfreeze Panes', 'view.unfreezePanes')]
}

function sortMenu(): MenuItem[] {
  return [m('Sort A to Z', 'data.sortAsc'), m('Sort Z to A', 'data.sortDesc'), m('Custom Sort…', 'data.sortCustom'), sep, m('Filter', 'data.filter'), m('Clear', 'data.clearFilter'), m('Reapply', 'data.reapplyFilter')]
}

function orientationMenu(): MenuItem[] {
  return [m('Angle Counterclockwise', 'format.rotate', 45), m('Angle Clockwise', 'format.rotate', 135), m('Vertical Text', 'format.rotate', 255), m('Rotate Text Up', 'format.rotate', 90), m('Rotate Text Down', 'format.rotate', 180), m('Horizontal (reset)', 'format.rotate', 0), sep, m('Format Cell Alignment…', 'format.cells', 'alignment')]
}

function numberMenu(): MenuItem[] {
  return [...FORMAT_PRESETS.map((p) => m(p.label, 'format.numberFormat', p.format)), sep, m('More Number Formats…', 'format.cells', 'number')]
}

function currencyMenu(): MenuItem[] {
  return [m('$ English (United States)', 'format.currency', '"$"#,##0.00'), m('£ English (United Kingdom)', 'format.currency', '"£"#,##0.00'), m('€ Euro', 'format.currency', '#,##0.00 "€"'), m('¥ Japanese', 'format.currency', '"¥"#,##0'), m('CHF Swiss', 'format.currency', '"CHF" #,##0.00'), sep, m('More Accounting Formats…', 'format.cells', 'number')]
}

function HomeTab(): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const sheetId = useDoc((s) => s.activeSheetId)
  const sel = useDoc((s) => s.selection)
  useDoc((s) => s.version)
  const painter = useUi((s) => s.painter)
  const sheet = wb.getSheet(sheetId)!
  const st = wb.styles.get(sheet.styleIdAt(sel.active.row, sel.active.col))
  const f = st.font ?? {}
  const al = st.alignment ?? {}
  const merged = !!sheet.mergeAt(sel.active.row, sel.active.col)
  const preset = presetFor(st.numberFormat)
  return (
    <>
      <RGroup label="Clipboard">
        <RSplit icon={ClipboardPaste} label="Paste" command="edit.paste" large items={() => [m('Paste', 'edit.paste'), m('Paste Values', 'edit.pasteValues'), m('Paste Formulas', 'edit.pasteFormulas'), m('Paste Formatting', 'edit.pasteFormats'), m('Transpose', 'edit.pasteTranspose'), sep, m('Paste Special…', 'edit.pasteSpecial')]} />
        <RStack>
          <RButton icon={Scissors} label="Cut" command="edit.cut" showLabel />
          <RButton icon={Copy} label="Copy" command="edit.copy" showLabel />
          <RButton
            icon={Paintbrush}
            label="Format Painter"
            showLabel
            active={!!painter}
            onClick={() => run('edit.formatPainter')}
            title="Format Painter (double-click to keep it on)"
          />
        </RStack>
      </RGroup>
      <RGroup label="Font">
        <RStack>
          <RRow>
            <RCombo label="Font" width={130} value={f.name ?? wb.props.defaultFont.name} options={FONTS} fontPreview onCommit={(v) => run('format.fontName', v)} />
            <RCombo label="Font Size" width={52} value={String(f.size ?? wb.props.defaultFont.size)} options={SIZES} onCommit={(v) => run('format.fontSize', v)} />
            <RButton label="Increase Font Size" command="format.fontGrow"><span className="rb-text-icon">A<sup>▲</sup></span></RButton>
            <RButton label="Decrease Font Size" command="format.fontShrink"><span className="rb-text-icon small">A<sup>▼</sup></span></RButton>
          </RRow>
          <RRow>
            <RButton icon={Bold} label="Bold" command="format.bold" active={!!f.bold} />
            <RButton icon={Italic} label="Italic" command="format.italic" active={!!f.italic} />
            <RSplit icon={Underline} label="Underline" command="format.underline" active={!!f.underline} items={() => [m('Underline', 'format.underline', 'single'), m('Double Underline', 'format.underline', 'double')]} />
            <RButton icon={Strikethrough} label="Strikethrough" command="format.strike" active={!!f.strike} />
            <RSplit icon={Grid3x3} label="Borders" command="format.borders" arg="bottom" items={bordersMenu} />
            <RColor icon={PaintBucket} label="Fill Color" command="format.fillColor" initial="#FFFF00" noneLabel="No Fill" />
            <RColor icon={Baseline} label="Font Color" command="format.fontColor" initial="#FF0000" noneLabel="Automatic" />
          </RRow>
        </RStack>
      </RGroup>
      <RGroup label="Alignment">
        <RStack>
          <RRow>
            <RButton icon={AlignVerticalJustifyStart} label="Top Align" command="format.valign" arg="top" active={al.vertical === 'top'} />
            <RButton icon={AlignVerticalJustifyCenter} label="Middle Align" command="format.valign" arg="middle" active={al.vertical === 'middle'} />
            <RButton icon={AlignVerticalJustifyEnd} label="Bottom Align" command="format.valign" arg="bottom" active={!al.vertical || al.vertical === 'bottom'} />
            <RDropdown label="Orientation" items={orientationMenu}><span className="rb-text-icon">ab↗</span></RDropdown>
            <RButton icon={WrapText} label="Wrap Text" command="format.wrap" active={!!al.wrapText} showLabel />
          </RRow>
          <RRow>
            <RButton icon={AlignLeft} label="Align Left" command="format.align" arg="left" active={al.horizontal === 'left'} />
            <RButton icon={AlignCenter} label="Center" command="format.align" arg="center" active={al.horizontal === 'center'} />
            <RButton icon={AlignRight} label="Align Right" command="format.align" arg="right" active={al.horizontal === 'right'} />
            <RButton icon={IndentDecrease} label="Decrease Indent" command="format.outdent" />
            <RButton icon={IndentIncrease} label="Increase Indent" command="format.indent" />
            <RSplit icon={TableCellsMerge} label="Merge & Center" command="format.merge" arg="toggle" active={merged} showLabel items={mergeMenu} />
          </RRow>
        </RStack>
      </RGroup>
      <RGroup label="Number">
        <RStack>
          <RRow>
            <RDropdown label={preset?.label ?? 'Custom'} title="Number Format" items={numberMenu} showLabel>
              <Hash size={14} />
            </RDropdown>
          </RRow>
          <RRow>
            <RSplit icon={DollarSign} label="Accounting Number Format" command="format.numberFormat" arg={FORMAT_PRESETS.find((p) => p.id === 'accounting')!.format} items={currencyMenu} />
            <RButton icon={Percent} label="Percent Style" command="format.percent" />
            <RButton label="Comma Style" command="format.comma"><span className="rb-text-icon">,</span></RButton>
            <RButton label="Increase Decimal" command="format.incDecimal"><span className="rb-text-icon small">.0→.00</span></RButton>
            <RButton label="Decrease Decimal" command="format.decDecimal"><span className="rb-text-icon small">.00→.0</span></RButton>
          </RRow>
        </RStack>
      </RGroup>
      <RGroup label="Styles">
        <RDropdown icon={Highlighter} label="Conditional Formatting" large items={cfMenu} />
        <RDropdown icon={Table} label="Format as Table" large items={() => [m('Format as Table', 'insert.table')]} />
        <RDropdown icon={Paintbrush} label="Cell Styles" large items={cellStylesMenu} />
      </RGroup>
      <RGroup label="Cells">
        <RSplit icon={Plus} label="Insert" command="insert.cells" large items={insertMenu} />
        <RSplit icon={Trash2} label="Delete" command="delete.cells" large items={deleteMenu} />
        <RDropdown icon={Rows3} label="Format" large items={formatMenu} />
      </RGroup>
      <RGroup label="Editing">
        <RStack>
          <RSplit icon={Sigma} label="AutoSum" command="formulas.autosum" arg="SUM" showLabel items={autosumMenu} />
          <RDropdown icon={Eraser} label="Clear" showLabel items={clearMenu} />
        </RStack>
        <RDropdown icon={ArrowDownAZ} label="Sort & Filter" large items={sortMenu} />
        <RDropdown icon={Search} label="Find & Select" large items={() => [m('Find…', 'edit.find'), m('Replace…', 'edit.replace'), m('Go To…', 'edit.goTo')]} />
      </RGroup>
      <RGroup label="Claude">
        <RButton icon={ClaudeLogo} label="Ask Claude" command="claude.focus" large />
      </RGroup>
    </>
  )
}

function InsertTab(): React.JSX.Element {
  return (
    <>
      <RGroup label="Tables">
        <RButton icon={Table} label="Table" command="insert.table" large />
      </RGroup>
      <RGroup label="Charts">
        <RButton icon={ChartColumn} label="Chart" command="insert.chart" large />
      </RGroup>
      <RGroup label="Cells">
        <RStack>
          <RButton icon={Rows3} label="Rows Above" command="insert.rowsAbove" showLabel />
          <RButton icon={Rows3} label="Rows Below" command="insert.rowsBelow" showLabel />
        </RStack>
        <RStack>
          <RButton icon={Columns3} label="Columns Left" command="insert.colsLeft" showLabel />
          <RButton icon={Columns3} label="Columns Right" command="insert.colsRight" showLabel />
        </RStack>
        <RButton icon={Plus} label="New Sheet" command="insert.sheet" large />
      </RGroup>
      <RGroup label="Links & Comments">
        <RButton icon={Link} label="Link" command="insert.hyperlink" large />
        <RButton icon={MessageSquare} label="Comment" command="insert.comment" large />
      </RGroup>
      <RGroup label="Function">
        <RButton icon={SquareFunction} label="Insert Function" command="insert.function" large />
      </RGroup>
    </>
  )
}

function FormulasTab(): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  useDoc((s) => s.version)
  const showFormulas = useUi((s) => s.showFormulas)
  return (
    <>
      <RGroup label="Function Library">
        <RButton icon={SquareFunction} label="Insert Function" command="insert.function" large />
        <RSplit icon={Sigma} label="AutoSum" command="formulas.autosum" arg="SUM" large items={autosumMenu} />
        <RDropdown icon={Calculator} label="Functions" large items={() => ['Financial', 'Logical', 'Text', 'Date & Time', 'Lookup & Reference', 'Math & Trig', 'Statistical', 'Information'].map((c) => m(c, 'insert.function', undefined, { action: () => useUi.getState().openDialog({ type: 'insertFunction', initial: c }) }))} />
      </RGroup>
      <RGroup label="Defined Names">
        <RButton icon={Tags} label="Name Manager" command="formulas.names" large />
      </RGroup>
      <RGroup label="Formula Auditing">
        <RButton icon={Eye} label="Show Formulas" command="formulas.showFormulas" active={showFormulas} large />
      </RGroup>
      <RGroup label="Calculation">
        <RDropdown icon={Calculator} label={`Calculation: ${wb.props.calcMode === 'manual' ? 'Manual' : 'Automatic'}`} large items={() => [m('Automatic', 'formulas.calcMode', 'automatic', { checked: wb.props.calcMode !== 'manual' }), m('Manual', 'formulas.calcMode', 'manual', { checked: wb.props.calcMode === 'manual' })]} />
        <RButton icon={RefreshCw} label="Calculate Now" command="formulas.recalc" large />
      </RGroup>
    </>
  )
}

function DataTab(): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const sheetId = useDoc((s) => s.activeSheetId)
  useDoc((s) => s.version)
  const af = !!wb.getSheet(sheetId)?.props.autoFilter
  return (
    <>
      <RGroup label="Sort & Filter">
        <RStack>
          <RButton icon={ArrowDownAZ} label="Sort A to Z" command="data.sortAsc" />
          <RButton icon={ArrowDownZA} label="Sort Z to A" command="data.sortDesc" />
        </RStack>
        <RButton icon={ListFilter} label="Sort" command="data.sortCustom" large />
        <RButton icon={Filter} label="Filter" command="data.filter" active={af} large />
        <RStack>
          <RButton icon={FunnelX} label="Clear" command="data.clearFilter" showLabel />
          <RButton icon={RefreshCw} label="Reapply" command="data.reapplyFilter" showLabel />
        </RStack>
      </RGroup>
      <RGroup label="Data Tools">
        <RButton icon={Columns3} label="Text to Columns" command="data.textToColumns" large />
        <RButton icon={Trash2} label="Remove Duplicates" command="data.removeDuplicates" large />
        <RButton icon={ShieldCheck} label="Data Validation" command="data.validation" large />
      </RGroup>
    </>
  )
}

function ViewTab(): React.JSX.Element {
  const wb = useDoc((s) => s.workbook)
  const sheetId = useDoc((s) => s.activeSheetId)
  useDoc((s) => s.version)
  const showFormulaBar = useUi((s) => s.showFormulaBar)
  const showClaude = useUi((s) => s.showClaude)
  const sheet = wb.getSheet(sheetId)!
  const check = (label: string, on: boolean, command: string) => (
    <label className="rb-check">
      <input type="checkbox" checked={on} onChange={() => { run(command); focusGrid() }} /> {label}
    </label>
  )
  return (
    <>
      <RGroup label="Show">
        <RStack>
          {check('Gridlines', sheet.props.showGridlines, 'view.toggleGridlines')}
          {check('Headings', sheet.props.showHeaders, 'view.toggleHeaders')}
          {check('Formula Bar', showFormulaBar, 'view.toggleFormulaBar')}
        </RStack>
      </RGroup>
      <RGroup label="Zoom">
        <RButton icon={ZoomIn} label="Zoom In" command="view.zoomIn" large />
        <RButton icon={ZoomOut} label="Zoom Out" command="view.zoomOut" large />
        <RStack>
          <RButton label="100%" command="view.zoomReset" showLabel />
          <RButton label="Zoom to Selection" command="view.zoomSelection" showLabel />
        </RStack>
      </RGroup>
      <RGroup label="Window">
        <RDropdown icon={Snowflake} label="Freeze Panes" large items={freezeMenu} />
        <RButton icon={ClaudeLogo} label="Claude Panel" command="view.toggleClaude" active={showClaude} large />
      </RGroup>
      <RGroup label="Protect">
        <RButton icon={Lock} label={sheet.props.protection?.enabled ? 'Unprotect Sheet' : 'Protect Sheet'} command="sheet.protect" large />
      </RGroup>
    </>
  )
}

const TABS = [
  ['home', 'Home'],
  ['insert', 'Insert'],
  ['formulas', 'Formulas'],
  ['data', 'Data'],
  ['view', 'View']
] as const

/** Keep every group reachable without the platform's full-height scrollbar. */
function RibbonBody({ tab }: { tab: typeof TABS[number][0] }): React.JSX.Element {
  const ref = useRef<HTMLDivElement>(null)
  const [edges, setEdges] = useState({ left: false, right: false })
  useLayoutEffect(() => {
    const el = ref.current!
    el.scrollLeft = 0
    const update = () => {
      const left = el.scrollLeft > 1
      const right = el.scrollLeft + el.clientWidth < el.scrollWidth - 1
      setEdges((old) => old.left === left && old.right === right ? old : { left, right })
    }
    const observer = new ResizeObserver(update)
    observer.observe(el)
    el.addEventListener('scroll', update)
    update()
    return () => {
      observer.disconnect()
      el.removeEventListener('scroll', update)
    }
  }, [tab])
  const scroll = (dir: number) => ref.current?.scrollBy({ left: dir * Math.max(200, ref.current.clientWidth * 0.7), behavior: 'smooth' })
  return (
    <div className="ribbon-content">
      <div className="ribbon-body" ref={ref} role="tabpanel">
        {tab === 'home' && <HomeTab />}
        {tab === 'insert' && <InsertTab />}
        {tab === 'formulas' && <FormulasTab />}
        {tab === 'data' && <DataTab />}
        {tab === 'view' && <ViewTab />}
      </div>
      {edges.left && <button className="ribbon-scroll left" aria-label="Scroll ribbon left" onMouseDown={(e) => e.preventDefault()} onClick={() => scroll(-1)}><ChevronLeft size={14} /></button>}
      {edges.right && <button className="ribbon-scroll right" aria-label="Scroll ribbon right" onMouseDown={(e) => e.preventDefault()} onClick={() => scroll(1)}><ChevronRight size={14} /></button>}
    </div>
  )
}

export function Ribbon(): React.JSX.Element {
  const tab = useUi((s) => s.ribbonTab)
  const collapsed = useUi((s) => s.ribbonCollapsed)
  const wb = useDoc((s) => s.workbook)
  useDoc((s) => s.version)
  return (
    <div className="ribbon">
      <div className="ribbon-tabs" role="tablist">
        <div className="qat">
          <button className="icon-btn" title="New (Ctrl+N)" aria-label="New" onClick={() => fileCmd('file.new')}><FilePlus size={15} /></button>
          <button className="icon-btn" title="Open (Ctrl+O)" aria-label="Open" onClick={() => fileCmd('file.open')}><FolderOpen size={15} /></button>
          <button className="icon-btn" title="Save (Ctrl+S)" aria-label="Save" onClick={() => fileCmd('file.save')}><Save size={15} /></button>
          <button className="icon-btn" disabled={!wb.canUndo} title={wb.canUndo ? `Undo ${wb.undoLabel ?? ''}` : "Can't Undo"} aria-label="Undo" onClick={() => { run('edit.undo'); focusGrid() }}><Undo2 size={15} /></button>
          <button className="icon-btn" disabled={!wb.canRedo} title={wb.canRedo ? `Redo ${wb.redoLabel ?? ''}` : "Can't Redo"} aria-label="Redo" onClick={() => { run('edit.redo'); focusGrid() }}><Redo2 size={15} /></button>
        </div>
        {TABS.map(([id, label]) => (
          <button
            key={id}
            role="tab"
            aria-selected={tab === id}
            className={`ribbon-tab ${tab === id ? 'active' : ''}`}
            onClick={() => useUi.getState().set({ ribbonTab: id, ribbonCollapsed: false })}
            onDoubleClick={() => useUi.getState().set({ ribbonCollapsed: !collapsed })}
          >
            {label}
          </button>
        ))}
        <ClaudeTopButton />
      </div>
      {!collapsed && <RibbonBody tab={tab} />}
    </div>
  )
}

/** Top-bar toggle for the Claude panel. Closing only hides the panel; the chat keeps running. */
function ClaudeTopButton(): React.JSX.Element {
  const open = useUi((s) => s.showClaude)
  return (
    <button
      className={`ribbon-claude-btn ${open ? 'active' : ''}`}
      aria-pressed={open}
      title={open ? 'Hide Claude (your chat stays open)' : 'Ask Claude (Ctrl+Shift+K)'}
      onClick={() => run(open ? 'view.toggleClaude' : 'claude.focus')}
    >
      <ClaudeLogo size={15} />
      <span>Claude</span>
    </button>
  )
}
