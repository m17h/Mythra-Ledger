/**
 * Ribbon-style toolbar: Home / Insert / Formulas / Data / View.
 */
import { useShallow } from 'zustand/react/shallow'
import { ribbonFormat, selectedSheet } from '../state/selectors'
import { editingFont } from '../editing/editState'
import { useShapeFormat } from '../objects/textCommands'
import { mainColor } from '../grid/fills'
import { familyOf, FONT_SIZES, fontLabel, fontOptions } from './fonts'
import {
  AlignCenter, AlignLeft, AlignRight, AlignVerticalJustifyCenter, AlignVerticalJustifyEnd, AlignVerticalJustifyStart,
  ArrowDownAZ, ArrowDownZA, Baseline, Bold, Calculator, ChartColumn, ClipboardPaste, Columns3, Copy, DollarSign, Eraser,
  Eye, EyeOff, Filter, FunnelX, Grid3x3, Highlighter, IndentDecrease, IndentIncrease, Italic, Link,
  BetweenHorizontalEnd, BetweenHorizontalStart, BetweenVerticalEnd, BetweenVerticalStart, ListFilter, MessageSquare, PaintBucket, Paintbrush, Percent, Plus, RefreshCw, Rows3, Scissors,
  Search, ShieldCheck, Sigma, Snowflake, Grid2x2, SquareFunction, Strikethrough, Table, TableCellsMerge, Tags, Trash2, Underline,
  WrapText, ZoomIn, ZoomOut, Lock, Hash, ChevronDown, ChevronUp
} from 'lucide-react'
import { useDoc } from '../state/doc'
import { useUi, type MenuItem } from '../state/ui'
import { run } from '../commands/registry'
import { currencyCode, region, US } from '@core/locale/region'
import { regionName } from '../state/region'
import { formatPresets, presetFor } from '../format/numfmt'
import { RButton, RColor, RCombo, RDropdown, RRow, RSplit, RStack } from './controls'
import { AdaptiveRibbon, AdaptiveGroup as RGroup } from './AdaptiveRibbon'
import { focusGrid } from '../grid/controller'
import { ClaudeLogo } from '../claude/ClaudeLogo'
import { PageLayoutTab, ReviewTab } from './FeatureTabs'
import { ContextualTabBody, ContextualTabs, InsertObjectGroups, type RibbonTabId } from '../objects/ObjectTabs'
import { AnalyzeGroup, FlashFillButton, ForecastGroup, PivotContextualTab, PivotTabBody, PivotTableButton, GetDataGroup, QueriesGroup } from '../analysis/AnalysisTabs'
import { filterButtonsOn } from '../grid/tableLook'
import { CellStylesButton } from './CellStylesButton'
import { FormatAsTableButton, OutlineGroup, TableContextualTab, TableTabBody } from '../tables/TableTab'
import { AutomateTab } from '../automate/AutomateTab'
import { useRef } from 'react'
import { customViewsBlocked } from '@core/commands'
import { switchMenu } from '../windows/windowActions'
import { useViews } from '../windows/state'
import { viewsApi } from '../windows/windows'
import { AppWindow, ArrowUpDown, Bookmark, Columns2, Combine, FileText, Globe, Layers, LayoutGrid, RotateCcw, SeparatorHorizontal, SlidersHorizontal } from 'lucide-react'
import { AuditButtons, NameButtons, WatchButton } from '../audit/FormulaTabParts'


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
    m(selectedSheet(useDoc.getState()).props.protection?.enabled ? 'Unprotect Sheet…' : 'Protect Sheet…', 'sheet.protect'),
    sep,
    m('Format Cells…', 'format.cells')
  ]
}

function freezeMenu(): MenuItem[] {
  return [m('Freeze Panes', 'view.freezePanes'), m('Freeze Top Row', 'view.freezeTopRow'), m('Freeze First Column', 'view.freezeFirstCol'), m('Unfreeze Panes', 'view.unfreezePanes')]
}

function sortMenu(): MenuItem[] {
  return [m('Sort A to Z', 'data.sortAsc'), m('Sort Z to A', 'data.sortDesc'), m('Custom Sort…', 'data.sortCustom'), sep, m('Filter', 'data.filter'), m('Clear', 'data.clearFilter'), m('Reapply', 'data.reapplyFilter'), m('Advanced…', 'data.advancedFilter')]
}

function orientationMenu(): MenuItem[] {
  return [m('Angle Counterclockwise', 'format.rotate', 45), m('Angle Clockwise', 'format.rotate', 135), m('Vertical Text', 'format.rotate', 255), m('Rotate Text Up', 'format.rotate', 90), m('Rotate Text Down', 'format.rotate', 180), m('Horizontal (reset)', 'format.rotate', 0), sep, m('Format Cell Alignment…', 'format.cells', 'alignment')]
}

function numberMenu(): MenuItem[] {
  return [...formatPresets().map((p) => m(p.label, 'format.numberFormat', p.format)), sep, m('More Number Formats…', 'format.cells', 'number')]
}

function currencyMenu(): MenuItem[] {
  const own = region() === US ? [] : [m(`${region().currency.symbol} ${regionName(region().tag)}`, 'format.currency', currencyCode()), sep]
  return [...own, m('$ English (United States)', 'format.currency', '"$"#,##0.00'), m('£ English (United Kingdom)', 'format.currency', '"£"#,##0.00'), m('€ Euro', 'format.currency', '#,##0.00 "€"'), m('¥ Japanese', 'format.currency', '"¥"#,##0'), m('CHF Swiss', 'format.currency', '"CHF" #,##0.00'), sep, m('More Accounting Formats…', 'format.cells', 'number')]
}

function HomeTab(): React.JSX.Element {
  const { style: st, merged, fontName, fontSize, theme } = useDoc(useShallow(ribbonFormat))
  const painter = useUi((s) => !!s.painter)
  // While text is edited, the font controls are about the characters selected there.
  const edited = useUi(useShallow((s) => editingFont(s.editing)))
  const shape = useShapeFormat()
  const f = edited ?? shape?.font ?? st.font ?? {}
  const al = shape ? { horizontal: shape.horizontal, vertical: shape.vertical, wrapText: shape.wrap } : st.alignment ?? {}
  const preset = presetFor(st.numberFormat)
  return (
    <>
      <RGroup label="Clipboard" icon={ClipboardPaste} priority={-1}>
        <RSplit icon={ClipboardPaste} label="Paste" command="edit.paste" large items={() => [m('Paste', 'edit.paste'), m('Paste Values', 'edit.pasteValues'), m('Paste Formulas', 'edit.pasteFormulas'), m('Paste Formatting', 'edit.pasteFormats'), m('Transpose', 'edit.pasteTranspose'), sep, m('Formulas & Number Formatting', 'edit.pasteAs', { mode: 'formulasAndNumberFormats' }), m('Values & Number Formatting', 'edit.pasteAs', { mode: 'valuesAndNumberFormats' }), m('Values & Source Formatting', 'edit.pasteAs', { mode: 'valuesAndFormats' }), m('No Borders', 'edit.pasteAs', { mode: 'noBorders' }), m('Keep Source Column Widths', 'edit.pasteAs', { mode: 'allAndColumnWidths' }), m('Paste Link', 'edit.pasteAs', { link: true }), sep, m('Picture', 'edit.pastePicture'), m('Linked Picture', 'edit.pasteLinkedPicture'), sep, m('Paste Special…', 'edit.pasteSpecial')]} />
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
      <RGroup label="Font" icon={Bold} priority={-1}>
        <RStack>
          <RRow>
            <RCombo label="Font" width={118} value={fontLabel(f, theme, fontName)} options={fontOptions(theme)} family={familyOf} onCommit={(v) => run('format.fontName', v)} />
            <RCombo label="Font Size" width={52} value={String(f.size ?? fontSize)} options={FONT_SIZES} onCommit={(v) => run('format.fontSize', v)} />
            <RButton label="Increase Font Size" command="format.fontGrow"><span className="rb-text-icon">A<sup>▲</sup></span></RButton>
            <RButton label="Decrease Font Size" command="format.fontShrink"><span className="rb-text-icon small">A<sup>▼</sup></span></RButton>
          </RRow>
          <RRow>
            <RButton icon={Bold} label="Bold" command="format.bold" active={!!f.bold} />
            <RButton icon={Italic} label="Italic" command="format.italic" active={!!f.italic} />
            <RSplit icon={Underline} label="Underline" command="format.underline" active={!!f.underline} items={() => [m('Underline', 'format.underline', 'single'), m('Double Underline', 'format.underline', 'double')]} />
            <RButton icon={Strikethrough} label="Strikethrough" command="format.strike" active={!!f.strike} />
            <RSplit icon={Grid3x3} label="Borders" command="format.borders" arg="bottom" items={bordersMenu} />
            <RColor icon={PaintBucket} label="Fill Color" command="format.fillColor" initial="#FFFF00" noneLabel="No Fill" value={mainColor(st.fill)} />
            <RColor icon={Baseline} label="Font Color" command="format.fontColor" initial="#FF0000" noneLabel="Automatic" value={f.color} />
          </RRow>
        </RStack>
      </RGroup>
      <RGroup label="Alignment" icon={AlignLeft} priority={-1}>
        <RStack>
          <RRow>
            <RButton icon={AlignVerticalJustifyStart} label="Top Align" command="format.valign" arg="top" active={al.vertical === 'top'} />
            <RButton icon={AlignVerticalJustifyCenter} label="Middle Align" command="format.valign" arg="middle" active={al.vertical === 'middle'} />
            <RButton icon={AlignVerticalJustifyEnd} label="Bottom Align" command="format.valign" arg="bottom" active={!al.vertical || al.vertical === 'bottom'} />
            <RDropdown label="Orientation" items={orientationMenu}><span className="rb-text-icon">ab↗</span></RDropdown>
            <RButton icon={WrapText} label="Wrap Text" command="format.wrap" active={!!al.wrapText} />
          </RRow>
          <RRow>
            <RButton icon={AlignLeft} label="Align Left" command="format.align" arg="left" active={al.horizontal === 'left'} />
            <RButton icon={AlignCenter} label="Center" command="format.align" arg="center" active={al.horizontal === 'center'} />
            <RButton icon={AlignRight} label="Align Right" command="format.align" arg="right" active={al.horizontal === 'right'} />
            <RButton icon={IndentDecrease} label="Decrease Indent" command="format.outdent" />
            <RButton icon={IndentIncrease} label="Increase Indent" command="format.indent" />
            <RSplit icon={TableCellsMerge} label="Merge & Center" command="format.merge" arg="toggle" active={merged} items={mergeMenu} />
          </RRow>
        </RStack>
      </RGroup>
      <RGroup label="Number" icon={Hash} priority={-1}>
        <RStack>
          <RRow>
            <RDropdown label={preset?.label ?? 'Custom'} title="Number Format" items={numberMenu} showLabel>
              <Hash size={14} />
            </RDropdown>
          </RRow>
          <RRow>
            <RSplit icon={DollarSign} label="Accounting Number Format" command="format.numberFormat" arg={formatPresets().find((p) => p.id === 'accounting')!.format} items={currencyMenu} />
            <RButton icon={Percent} label="Percent Style" command="format.percent" />
            <RButton label="Comma Style" command="format.comma"><span className="rb-text-icon">,</span></RButton>
            <RButton label="Increase Decimal" command="format.incDecimal"><span className="rb-text-icon small">.0→.00</span></RButton>
            <RButton label="Decrease Decimal" command="format.decDecimal"><span className="rb-text-icon small">.00→.0</span></RButton>
          </RRow>
        </RStack>
      </RGroup>
      <RGroup label="Styles" icon={Paintbrush}>
        <RStack>
          <RDropdown icon={Highlighter} label="Conditional Formatting" showLabel items={cfMenu} />
          <FormatAsTableButton />
          <CellStylesButton />
        </RStack>
      </RGroup>
      <RGroup label="Cells" icon={Rows3} compact>
        <RSplit icon={Plus} label="Insert" command="insert.cells" large items={insertMenu} />
        <RSplit icon={Trash2} label="Delete" command="delete.cells" large items={deleteMenu} />
        <RDropdown icon={Rows3} label="Format" large items={formatMenu} />
      </RGroup>
      <RGroup label="Editing" icon={Search}>
        <RStack>
          <RSplit icon={Sigma} label="AutoSum" command="formulas.autosum" arg="SUM" showLabel items={autosumMenu} />
          <RDropdown icon={Eraser} label="Clear" showLabel items={clearMenu} />
        </RStack>
        <RStack>
          <RDropdown icon={ArrowDownAZ} label="Sort & Filter" showLabel items={sortMenu} />
          <RDropdown icon={Search} label="Find & Select" showLabel items={() => [m('Find…', 'edit.find'), m('Replace…', 'edit.replace'), m('Go To…', 'edit.goTo'), m('Go To Special…', 'edit.goToSpecial'), m('Selection Pane…', 'object.selectionPane'), sep, m('Formulas', 'edit.selectSpecial', { kind: 'formulas' }), m('Notes', 'edit.selectSpecial', { kind: 'notes' }), m('Conditional Formatting', 'edit.selectSpecial', { kind: 'conditionalFormats' }), m('Constants', 'edit.selectSpecial', { kind: 'constants' }), m('Data Validation', 'edit.selectSpecial', { kind: 'validation' }), m('Visible Cells Only', 'edit.selectVisible')]} />
        </RStack>
      </RGroup>
    </>
  )
}

function InsertTab(): React.JSX.Element {
  return (
    <>
      <RGroup label="Tables" icon={Table}>
        <PivotTableButton />
        <RButton icon={Table} label="Table" command="insert.table" large />
      </RGroup>
      <InsertObjectGroups />
      <RGroup label="Cells" icon={Rows3} compact>
        <RStack>
          <RButton icon={BetweenHorizontalStart} label="Rows Above" command="insert.rowsAbove" showLabel />
          <RButton icon={BetweenHorizontalEnd} label="Rows Below" command="insert.rowsBelow" showLabel />
        </RStack>
        <RStack>
          <RButton icon={BetweenVerticalStart} label="Columns Left" command="insert.colsLeft" showLabel />
          <RButton icon={BetweenVerticalEnd} label="Columns Right" command="insert.colsRight" showLabel />
        </RStack>
        <RButton icon={Plus} label="New Sheet" command="insert.sheet" large />
      </RGroup>
      <RGroup label="Links & Comments" icon={Link} compact>
        <RButton icon={Link} label="Link" command="insert.hyperlink" large />
        <RButton icon={MessageSquare} label="Comment" command="insert.comment" large />
      </RGroup>
      <RGroup label="Function" icon={SquareFunction}>
        <RButton icon={SquareFunction} label="Insert Function" command="insert.function" large />
      </RGroup>
    </>
  )
}

function FormulasTab(): React.JSX.Element {
  const calcMode = useDoc((s) => s.workbook.props.calcMode)
  const showFormulas = useUi((s) => s.showFormulas)
  return (
    <>
      <RGroup label="Function Library" icon={SquareFunction} compact>
        <RButton icon={SquareFunction} label="Insert Function" command="insert.function" large />
        <RSplit icon={Sigma} label="AutoSum" command="formulas.autosum" arg="SUM" large items={autosumMenu} />
        <RDropdown icon={Calculator} label="Functions" large items={() => ['Financial', 'Logical', 'Text', 'Date & Time', 'Lookup & Reference', 'Math & Trig', 'Statistical', 'Information'].map((c) => m(c, 'insert.function', undefined, { action: () => useUi.getState().openDialog({ type: 'insertFunction', initial: c }) }))} />
      </RGroup>
      <RGroup label="Defined Names" icon={Tags}>
        <RButton icon={Tags} label="Name Manager" command="formulas.names" large />
        <NameButtons />
      </RGroup>
      <RGroup label="Formula Auditing" icon={Eye}>
        <AuditButtons />
        <RButton icon={Eye} label="Show Formulas" command="formulas.showFormulas" active={showFormulas} large />
        <WatchButton />
      </RGroup>
      <RGroup label="Calculation" icon={Calculator} compact>
        <RDropdown icon={Calculator} label={`Calculation: ${calcMode === 'manual' ? 'Manual' : calcMode === 'autoNoTable' ? 'No Tables' : 'Automatic'}`} large items={() => [m('Automatic', 'formulas.calcMode', 'automatic', { checked: calcMode === 'automatic' }), m('Automatic Except for Data Tables', 'formulas.calcMode', 'autoNoTable', { checked: calcMode === 'autoNoTable' }), m('Manual', 'formulas.calcMode', 'manual', { checked: calcMode === 'manual' })]} />
        <RStack>
          <RButton icon={RefreshCw} label="Calculate Now" command="formulas.recalc" showLabel />
          <RButton icon={Globe} label="Calculate Everything" title="Calculate every formula and read web addresses again" command="formulas.recalcAll" showLabel />
        </RStack>
      </RGroup>
    </>
  )
}

function DataTab(): React.JSX.Element {
  const af = useDoc((s) => filterButtonsOn(selectedSheet(s), s.selection.active))
  return (
    <>
      <GetDataGroup />
      <QueriesGroup />
      <RGroup label="Sort & Filter" icon={Filter}>
        <RStack>
          <RButton icon={ArrowDownAZ} label="Sort A to Z" command="data.sortAsc" />
          <RButton icon={ArrowDownZA} label="Sort Z to A" command="data.sortDesc" />
        </RStack>
        <RButton icon={ListFilter} label="Sort" command="data.sortCustom" large />
        <RButton icon={Filter} label="Filter" command="data.filter" active={af} large />
        <RStack>
          <RButton icon={FunnelX} label="Clear" command="data.clearFilter" showLabel />
          <RButton icon={RefreshCw} label="Reapply" command="data.reapplyFilter" showLabel />
          <RButton icon={SlidersHorizontal} label="Advanced" command="data.advancedFilter" showLabel />
        </RStack>
      </RGroup>
      <RGroup label="Data Tools" icon={ShieldCheck} compact>
        <RButton icon={Columns3} label="Text to Columns" command="data.textToColumns" large />
        <FlashFillButton />
        <RButton icon={Trash2} label="Remove Duplicates" command="data.removeDuplicates" large />
        <RButton icon={ShieldCheck} label="Data Validation" command="data.validation" large />
        <RButton icon={Combine} label="Consolidate" command="data.consolidate" large title="Consolidate: one summary out of several ranges" />
      </RGroup>
      <ForecastGroup />
      <OutlineGroup />
      <AnalyzeGroup />
    </>
  )
}

function WindowButtons(): React.JSX.Element {
  const pair = useViews((s) => s.pair), at = useRef<HTMLSpanElement>(null)
  return (
    <>
      <RButton icon={AppWindow} label="New Window" command="view.newWindow" title="Another window on this workbook" large />
      <RButton icon={LayoutGrid} label="Arrange All" command="view.arrangeAll" large />
      <RStack>
        <RButton icon={Columns2} label="View Side by Side" command="view.sideBySide" active={!!pair} showLabel />
        <RButton icon={ArrowUpDown} label="Synchronous Scrolling" command="view.syncScroll" active={!!pair?.sync} showLabel />
        <RButton icon={RotateCcw} label="Reset Window Position" command="view.resetWindows" showLabel />
      </RStack>
      <span ref={at} style={{ display: 'contents' }}><RButton icon={Layers} label="Switch Windows" onClick={() => { const b = at.current!.querySelector('button')!, r = b.getBoundingClientRect(); void switchMenu({ x: r.left, y: r.bottom + 2 }, b) }} disabled={!viewsApi()} large /></span>
    </>
  )
}

function ViewTab(): React.JSX.Element {
  const sheet = useDoc(useShallow((s) => {
    const p = selectedSheet(s).props
    return { showGridlines: p.showGridlines, showHeaders: p.showHeaders, view: p.view }
  }))
  const showFormulaBar = useUi((s) => s.showFormulaBar)
  const showClaude = useUi((s) => s.showClaude)
  const blocked = useDoc((s) => customViewsBlocked(s.workbook))
  const split = useDoc((s) => !!s.workbook.getSheet(s.activeSheetId)?.props.split)
  const check = (label: string, on: boolean, command: string) => (
    <label className="rb-check">
      <input type="checkbox" checked={on} onChange={() => { run(command); focusGrid() }} /> {label}
    </label>
  )
  return (
    <>
      <RGroup label="Show" icon={Eye}>
        <RStack>
          {check('Gridlines', sheet.showGridlines, 'view.toggleGridlines')}
          {check('Headings', sheet.showHeaders, 'view.toggleHeaders')}
          {check('Formula Bar', showFormulaBar, 'view.toggleFormulaBar')}
        </RStack>
      </RGroup>
      <RGroup label="Zoom" icon={ZoomIn}>
        <RButton icon={ZoomIn} label="Zoom In" command="view.zoomIn" large />
        <RButton icon={ZoomOut} label="Zoom Out" command="view.zoomOut" large />
        <RStack>
          <RButton label="100%" command="view.zoomReset" showLabel />
          <RButton label="Zoom to Selection" command="view.zoomSelection" showLabel />
        </RStack>
      </RGroup>
      <RGroup label="Window" icon={Snowflake} compact>
        <RDropdown icon={Snowflake} label="Freeze Panes" large items={freezeMenu} />
        <RStack>
          <RButton icon={Grid2x2} label="Split" command="view.split" active={split} showLabel />
          <RButton icon={EyeOff} label="Hide" command="view.hideWindow" title="Hide this window; it stays open" showLabel />
          <RButton icon={Eye} label="Unhide" command="view.unhideWindow" title="Show a hidden window again" showLabel />
        </RStack>
        <WindowButtons />
        <RButton icon={ClaudeLogo} label="Claude Panel" command="view.toggleClaude" active={showClaude} large />
      </RGroup>
      <RGroup label="Workbook Views" icon={Lock} compact>
        <RButton icon={Rows3} label="Normal" command="view.normal" active={!sheet.view} large />
        <RButton icon={SeparatorHorizontal} label="Page Break Preview" command="view.pageBreaks" active={sheet.view === 'pageBreakPreview'} large />
        <RButton icon={FileText} label="Page Layout" command="view.pageLayout" active={sheet.view === 'pageLayout'} large />
        <RButton icon={Bookmark} label="Custom Views" command="view.customViews" title={blocked ?? 'Keep and show ways of showing the workbook'} large />
      </RGroup>
    </>
  )
}

const TABS = [
  ['home', 'Home'],
  ['insert', 'Insert'],
  ['pageLayout', 'Page Layout'],
  ['formulas', 'Formulas'],
  ['data', 'Data'],
  ['review', 'Review'],
  ['view', 'View'],
  ['automate', 'Automate']
] as const

/** A fresh measurement owner per tab prevents stale reductions or open group popups. */
function RibbonBody({ tab }: { tab: RibbonTabId }): React.JSX.Element {
  return (
    <div className="ribbon-content">
      <AdaptiveRibbon key={tab}>
        {tab === 'home' && <HomeTab />}
        {tab === 'insert' && <InsertTab />}
        {tab === 'formulas' && <FormulasTab />}
        {tab === 'data' && <DataTab />}
        {tab === 'pageLayout' && <PageLayoutTab />}
        {tab === 'review' && <ReviewTab />}
        {tab === 'view' && <ViewTab />}
        {tab === 'automate' && <AutomateTab />}
        <ContextualTabBody tab={tab} />
        <PivotTabBody tab={tab} />
        <TableTabBody tab={tab} />
      </AdaptiveRibbon>
    </div>
  )
}

export function Ribbon(): React.JSX.Element {
  const tab = useUi((s) => s.ribbonTab)
  const collapsed = useUi((s) => s.ribbonCollapsed)
  return (
    <div className={`ribbon ${collapsed ? 'collapsed' : ''}`}>
      <div className="ribbon-tabs" role="tablist" aria-label="Ribbon">
        <button className="ribbon-file" aria-haspopup="dialog" onClick={() => useUi.getState().set({ backstage: 'info', menu: null })}>File</button>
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
        <ContextualTabs tab={tab} collapsed={collapsed} />
        <PivotContextualTab tab={tab} collapsed={collapsed} />
        <TableContextualTab tab={tab} collapsed={collapsed} />
        <span className="ribbon-tabs-spacer" />
        <button className="icon-btn ribbon-collapse" aria-label={collapsed ? 'Pin the ribbon' : 'Collapse the ribbon'} title={collapsed ? 'Pin the Ribbon' : 'Collapse the Ribbon'} onClick={() => useUi.getState().set({ ribbonCollapsed: !collapsed })}>
          {collapsed ? <ChevronDown size={14} /> : <ChevronUp size={14} />}
        </button>
      </div>
      {!collapsed && <RibbonBody tab={tab} />}
    </div>
  )
}
