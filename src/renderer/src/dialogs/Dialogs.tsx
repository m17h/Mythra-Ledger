/**
 * Renders the currently open dialog from ui.dialog.
 *
 * The store closes a dialog immediately (results, promises and focus restoration don't wait); only
 * the visual unmount is delayed so the last dialog can animate out. Modal/MessageDialog read the
 * phase from DialogClosingContext.
 */
import { Fragment, lazy, Suspense } from 'react'
import { useUi, type DialogState } from '../state/ui'
import { MOTION, usePresentValue } from '../motion/presence'
import { DialogClosingContext, Modal } from './Modal'
import { ArrangeWindowsDialog, CompareWindowsDialog, CustomViewsDialog, UnhideWindowDialog } from '../windows/WindowDialogs'
const VersionNameDialog = lazy(() => import('../versions/VersionOptions').then(m => ({ default: m.VersionNameDialog })))
const FormatCellsDialog = lazy(() => import('./FormatCellsDialog').then(m => ({ default: m.FormatCellsDialog })))
const FindDialog = lazy(() => import('./FindDialog').then(m => ({ default: m.FindDialog })))
const ConditionalDialog = lazy(() => import('./ConditionalDialog').then(m => ({ default: m.ConditionalDialog })))
const ValidationDialog = lazy(() => import('./ValidationDialog').then(m => ({ default: m.ValidationDialog })))
const PageSetupDialog = lazy(() => import('./PageSetupDialog').then(m => ({ default: m.PageSetupDialog })))
const SpellingDialog = lazy(() => import('./SpellingDialog').then(m => ({ default: m.SpellingDialog })))
const ObjectLinkDialog = lazy(() => import('./MiscDialogs').then(m => ({ default: m.ObjectLinkDialog })))
const HyperlinkDialog = lazy(() => import('./MiscDialogs').then(m => ({ default: m.HyperlinkDialog })))
const InsertCellsDialog = lazy(() => import('./MiscDialogs').then(m => ({ default: m.InsertCellsDialog })))
const MessageDialog = lazy(() => import('./MiscDialogs').then(m => ({ default: m.MessageDialog })))
const SizeDialog = lazy(() => import('./MiscDialogs').then(m => ({ default: m.SizeDialog })))
const UnhideSheetDialog = lazy(() => import('./MiscDialogs').then(m => ({ default: m.UnhideSheetDialog })))
const ChartDialog = lazy(() => import('../charts/ChartDialog').then(m => ({ default: m.ChartDialog })))
const MoveChartDialog = lazy(() => import('../charts/ChartDialogs').then(m => ({ default: m.MoveChartDialog })))
const ChartTemplateDialog = lazy(() => import('../charts/ChartDialogs').then(m => ({ default: m.ChartTemplateDialog })))
const SparklineDialog = lazy(() => import('../objects/ObjectDialogs').then(m => ({ default: m.SparklineDialog })))
const FunctionArgsDialog = lazy(() => import('../analysis/FunctionDialogs').then(m => ({ default: m.FunctionArgsDialog })))
const InsertFunctionDialog = lazy(() => import('../analysis/FunctionDialogs').then(m => ({ default: m.InsertFunctionDialog })))
const GoalSeekDialog = lazy(() => import('../analysis/GoalSeekDialog').then(m => ({ default: m.GoalSeekDialog })))
const PivotCreateDialog = lazy(() => import('../analysis/PivotDialogs').then(m => ({ default: m.PivotCreateDialog })))
const PivotDialog = lazy(() => import('../analysis/PivotSettings').then(m => ({ default: m.PivotDialog })))
const PivotValueFieldDialog = lazy(() => import('../analysis/PivotDialogs').then(m => ({ default: m.PivotValueFieldDialog })))
const styleDialogs = () => import('./StyleDialogs')
const CellStyleDialog = lazy(() => styleDialogs().then(m => ({ default: m.CellStyleDialog })))
const TabColorDialog = lazy(() => styleDialogs().then(m => ({ default: m.TabColorDialog })))
const MergeStylesDialog = lazy(() => styleDialogs().then(m => ({ default: m.MergeStylesDialog })))
const ThemeColorsDialog = lazy(() => styleDialogs().then(m => ({ default: m.ThemeColorsDialog })))
const ThemeFontsDialog = lazy(() => styleDialogs().then(m => ({ default: m.ThemeFontsDialog })))
const tableDialogs = () => import('../tables/TableDialogs')
const CreateTableDialog = lazy(() => tableDialogs().then(m => ({ default: m.CreateTableDialog })))
const ResizeTableDialog = lazy(() => tableDialogs().then(m => ({ default: m.ResizeTableDialog })))
const RemoveDuplicatesDialog = lazy(() => tableDialogs().then(m => ({ default: m.RemoveDuplicatesDialog })))
const GroupDialog = lazy(() => tableDialogs().then(m => ({ default: m.GroupDialog })))
const OutlineSettingsDialog = lazy(() => tableDialogs().then(m => ({ default: m.OutlineSettingsDialog })))
const SubtotalDialog = lazy(() => tableDialogs().then(m => ({ default: m.SubtotalDialog })))

const auditDialogs = () => import('../audit/AuditDialogs')
const selectDialogs = () => import('../audit/SelectDialogs')
const listDialogs = () => import('../audit/ListDialogs')
const nameDialogs = () => import('../audit/NameDialogs')
const ErrorCheckingDialog = lazy(() => auditDialogs().then(m => ({ default: m.ErrorCheckingDialog })))
const EvaluateDialog = lazy(() => auditDialogs().then(m => ({ default: m.EvaluateDialog })))
const GoToDialog = lazy(() => selectDialogs().then(m => ({ default: m.GoToDialog })))
const GoToSpecialDialog = lazy(() => selectDialogs().then(m => ({ default: m.GoToSpecialDialog })))
const PasteSpecialDialog = lazy(() => selectDialogs().then(m => ({ default: m.PasteSpecialDialog })))
const SortDialog = lazy(() => listDialogs().then(m => ({ default: m.SortDialog })))
const AdvancedFilterDialog = lazy(() => listDialogs().then(m => ({ default: m.AdvancedFilterDialog })))
const NamesDialog = lazy(() => nameDialogs().then(m => ({ default: m.NamesDialog })))
const DefineNameDialog = lazy(() => nameDialogs().then(m => ({ default: m.DefineNameDialog })))
const CreateNamesDialog = lazy(() => nameDialogs().then(m => ({ default: m.CreateNamesDialog })))
const PasteNameDialog = lazy(() => nameDialogs().then(m => ({ default: m.PasteNameDialog })))
const slicerDialogs = () => import('../slicers/SlicerDialogs')
const InsertSlicersDialog = lazy(() => slicerDialogs().then(m => ({ default: m.InsertSlicersDialog })))
const SlicerSettingsDialog = lazy(() => slicerDialogs().then(m => ({ default: m.SlicerSettingsDialog })))
const ConnectionsDialog = lazy(() => slicerDialogs().then(m => ({ default: m.ConnectionsDialog })))
const PivotConnectionsDialog = lazy(() => slicerDialogs().then(m => ({ default: m.PivotConnectionsDialog })))
const ControlDialog = lazy(() => import('../objects/ControlDialog').then(m => ({ default: m.ControlDialog })))
const whatIfDialogs = () => import('../whatif/WhatIfDialogs')
const DataTableDialog = lazy(() => whatIfDialogs().then(m => ({ default: m.DataTableDialog })))
const ScenarioDialog = lazy(() => whatIfDialogs().then(m => ({ default: m.ScenarioDialog })))
const ConsolidateDialog = lazy(() => whatIfDialogs().then(m => ({ default: m.ConsolidateDialog })))
const queryDialogs = () => import('../data/QueryDialogs')
const WebDialog = lazy(() => queryDialogs().then(m => ({ default: m.WebDialog })))
const RangeDialog = lazy(() => queryDialogs().then(m => ({ default: m.RangeDialog })))
const LoadDialog = lazy(() => queryDialogs().then(m => ({ default: m.LoadDialog })))
const QueryPropertiesDialog = lazy(() => queryDialogs().then(m => ({ default: m.QueryPropertiesDialog })))
const QueryTextDialog = lazy(() => queryDialogs().then(m => ({ default: m.QueryTextDialog })))
const LinksDialog = lazy(() => import('../data/LinksDialog').then(m => ({ default: m.LinksDialog })))
const SolverDialog = lazy(() => import('../whatif/SolverDialog').then(m => ({ default: m.SolverDialog })))
const ForecastDialog = lazy(() => import('../whatif/ForecastDialog').then(m => ({ default: m.ForecastDialog })))
const AnalysisDialog = lazy(() => import('../whatif/AnalysisDialog').then(m => ({ default: m.AnalysisDialog })))
const actionDialogs = () => import('../automate/ActionDialogs')
const RunDialog = lazy(() => actionDialogs().then(m => ({ default: m.RunDialog })))
const ProgressDialog = lazy(() => actionDialogs().then(m => ({ default: m.ProgressDialog })))
const ActionList = lazy(() => actionDialogs().then(m => ({ default: m.ActionList })))
const AssignDialog = lazy(() => actionDialogs().then(m => ({ default: m.AssignDialog })))
const ActionEditor = lazy(() => import('../automate/ActionEditor').then(m => ({ default: m.ActionEditor })))

const protectionDialogs = () => import('../protection/ProtectionDialogs')
const PasswordDialog = lazy(() => protectionDialogs().then(m => ({ default: m.PasswordDialog })))
const ProtectSheetDialog = lazy(() => protectionDialogs().then(m => ({ default: m.ProtectSheetDialog })))
const ProtectWorkbookDialog = lazy(() => protectionDialogs().then(m => ({ default: m.ProtectWorkbookDialog })))
const EditRangesDialog = lazy(() => protectionDialogs().then(m => ({ default: m.EditRangesDialog })))
const SaveOptionsDialog = lazy(() => protectionDialogs().then(m => ({ default: m.SaveOptionsDialog })))
const EncryptDialog = lazy(() => protectionDialogs().then(m => ({ default: m.EncryptDialog })))

function DialogBody({ d }: { d: DialogState }): React.JSX.Element | null {
  switch (d.type) {
    case 'formatCells': return <FormatCellsDialog tab={d.tab} />
    case 'find': return <FindDialog replace={d.replace} />
    case 'goTo': return <GoToDialog />
    case 'sort': return <SortDialog />
    case 'names': return <NamesDialog />
    case 'size': return <SizeDialog axis={d.axis} />
    case 'conditional': return <ConditionalDialog preset={d.preset} />
    case 'validation': return <ValidationDialog />
    case 'pasteSpecial': return <PasteSpecialDialog />
    case 'insertFunction': return <InsertFunctionDialog initial={d.initial} />
    case 'hyperlink': return <HyperlinkDialog />
    case 'objectLink': return <ObjectLinkDialog />
    case 'control': return <ControlDialog sheetId={d.sheetId} id={d.id} />
    case 'insertSlicers': return <InsertSlicersDialog target={d.target} timeline={d.timeline} field={d.field} />
    case 'slicerSettings': return <SlicerSettingsDialog sheetId={d.sheetId} id={d.id} />
    case 'slicerConnections': return <ConnectionsDialog sheetId={d.sheetId} id={d.id} />
    case 'pivotConnections': return <PivotConnectionsDialog pivotId={d.pivotId} />
    case 'unhideSheet': return <UnhideSheetDialog />
    case 'message': return <MessageDialog d={d} />
    case 'insertCells': return <InsertCellsDialog mode={d.mode} />
    case 'pageSetup': return <PageSetupDialog tab={d.tab} />
    case 'spelling': return <SpellingDialog />
    case 'chart': return <ChartDialog sheetId={d.sheetId} chartId={d.chartId} page={d.page} />
    case 'moveChart': return <MoveChartDialog sheetId={d.sheetId} chartId={d.chartId} />
    case 'chartTemplate': return <ChartTemplateDialog sheetId={d.sheetId} chartId={d.chartId} />
    case 'sparklines': return <SparklineDialog sparkType={d.sparkType} />
    case 'functionArgs': return <FunctionArgsDialog name={d.name} args={d.args} replace={d.replace} />
    case 'goalSeek': return <GoalSeekDialog />
    case 'dataTable': return <DataTableDialog />
    case 'scenarios': return <ScenarioDialog />
    case 'solver': return <SolverDialog />
    case 'forecastSheet': return <ForecastDialog />
    case 'consolidate': return <ConsolidateDialog />
    case 'editLinks': return <LinksDialog />
    case 'queryWeb': return <WebDialog />
    case 'queryRange': return <RangeDialog />
    case 'loadQuery': return <LoadDialog id={d.id} />
    case 'queryProperties': return <QueryPropertiesDialog id={d.id} />
    case 'queryText': return <QueryTextDialog id={d.id} />
    case 'dataAnalysis': return <AnalysisDialog />
    case 'actionRun': return <RunDialog kept={d.kept} />
    case 'actionProgress': return <ProgressDialog />
    case 'actionEditor': return <ActionEditor d={d} />
    case 'actionList': return <ActionList />
    case 'assignAction': return <AssignDialog sheetId={d.sheetId} id={d.id} />
    case 'pivotCreate': return <PivotCreateDialog pivotId={d.pivotId} chart={d.chart} />
    case 'pivot': return <PivotDialog d={d} />
    case 'pivotValueField': return <PivotValueFieldDialog sheetId={d.sheetId} pivotId={d.pivotId} index={d.index} showAs={d.showAs} />
    case 'createTable': return <CreateTableDialog styleName={d.styleName} />
    case 'resizeTable': return <ResizeTableDialog tableId={d.tableId} />
    case 'customViews': return <CustomViewsDialog />
    case 'arrangeWindows': return <ArrangeWindowsDialog />
    case 'compareWindows': return <CompareWindowsDialog windows={d.windows} />
    case 'unhideWindow': return <UnhideWindowDialog windows={d.windows} />
    case 'removeDuplicates': return <RemoveDuplicatesDialog />
    case 'group': return <GroupDialog ungroup={d.ungroup} />
    case 'outlineSettings': return <OutlineSettingsDialog />
    case 'subtotal': return <SubtotalDialog />
    case 'errorChecking': return <ErrorCheckingDialog />
    case 'evaluateFormula': return <EvaluateDialog />
    case 'goToSpecial': return <GoToSpecialDialog />
    case 'defineName': return <DefineNameDialog edit={d.edit} />
    case 'createNames': return <CreateNamesDialog />
    case 'pasteName': return <PasteNameDialog />
    case 'cellStyle': return <CellStyleDialog mode={d.mode} name={d.name} />
    case 'tabColor': return <TabColorDialog sheetId={d.sheetId} />
    case 'mergeStyles': return <MergeStylesDialog />
    case 'themeColors': return <ThemeColorsDialog />
    case 'themeFonts': return <ThemeFontsDialog />
    case 'advancedFilter': return <AdvancedFilterDialog />
    case 'password': return <PasswordDialog d={d} />
    case 'versionName': return <VersionNameDialog d={d} />
    case 'protectSheet': return <ProtectSheetDialog />
    case 'protectWorkbook': return <ProtectWorkbookDialog />
    case 'editRanges': return <EditRangesDialog />
    case 'encrypt': return <EncryptDialog d={d} />
    case 'saveOptions': return <SaveOptionsDialog />
    default: return null
  }
}

const dialogIds = new WeakMap<object, number>()
let dialogSeq = 0

export function Dialogs(): React.JSX.Element | null {
  const d = useUi((s) => s.dialog)
  const shown = usePresentValue(d, MOTION.fast)
  if (!shown.value) return null
  // Every opened dialog gets a fresh instance, so one opened while the previous is still
  // animating out never inherits its state.
  let id = dialogIds.get(shown.value)
  if (id === undefined) dialogIds.set(shown.value, (id = ++dialogSeq))
  return (
    <DialogClosingContext.Provider value={shown.closing}>
      <Fragment key={id}>
        <Suspense fallback={<Modal title="Loading dialog…"><p role="status">Loading…</p></Modal>}><DialogBody d={shown.value} /></Suspense>
      </Fragment>
    </DialogClosingContext.Provider>
  )
}
