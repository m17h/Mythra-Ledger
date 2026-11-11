/**
 * Renders the currently open dialog from ui.dialog.
 *
 * The store closes a dialog immediately (results, promises and focus restoration don't wait); only
 * the visual unmount is delayed so the last dialog can animate out. Modal/MessageDialog read the
 * phase from DialogClosingContext.
 */
import { Fragment } from 'react'
import { useUi, type DialogState } from '../state/ui'
import { MOTION, usePresentValue } from '../motion/presence'
import { DialogClosingContext } from './Modal'
import { FormatCellsDialog } from './FormatCellsDialog'
import { FindDialog } from './FindDialog'
import { ConditionalDialog } from './ConditionalDialog'
import { ValidationDialog } from './ValidationDialog'
import { PageSetupDialog } from './PageSetupDialog'
import { SpellingDialog } from './SpellingDialog'
import {
  CommentDialog, GoToDialog, HyperlinkDialog, InsertCellsDialog, MessageDialog, NamesDialog,
  PasteSpecialDialog, SizeDialog, SortDialog, UnhideSheetDialog
} from './MiscDialogs'
import { ChartDialog, SparklineDialog } from '../objects/ObjectDialogs'
import { FunctionArgsDialog, InsertFunctionDialog } from '../analysis/FunctionDialogs'
import { GoalSeekDialog } from '../analysis/GoalSeekDialog'
import { PivotCreateDialog, PivotValueFieldDialog } from '../analysis/PivotDialogs'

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
    case 'comment': return <CommentDialog />
    case 'unhideSheet': return <UnhideSheetDialog />
    case 'message': return <MessageDialog d={d} />
    case 'insertCells': return <InsertCellsDialog mode={d.mode} />
    case 'pageSetup': return <PageSetupDialog tab={d.tab} />
    case 'spelling': return <SpellingDialog />
    case 'chart': return <ChartDialog sheetId={d.sheetId} chartId={d.chartId} page={d.page} />
    case 'sparklines': return <SparklineDialog sparkType={d.sparkType} />
    case 'functionArgs': return <FunctionArgsDialog name={d.name} args={d.args} replace={d.replace} />
    case 'goalSeek': return <GoalSeekDialog />
    case 'pivotCreate': return <PivotCreateDialog pivotId={d.pivotId} />
    case 'pivotValueField': return <PivotValueFieldDialog sheetId={d.sheetId} pivotId={d.pivotId} index={d.index} />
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
        <DialogBody d={shown.value} />
      </Fragment>
    </DialogClosingContext.Provider>
  )
}
