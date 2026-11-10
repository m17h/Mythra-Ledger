/**
 * Renders the currently open dialog from ui.dialog.
 */
import { useUi } from '../state/ui'
import { FormatCellsDialog } from './FormatCellsDialog'
import { FindDialog } from './FindDialog'
import { ConditionalDialog } from './ConditionalDialog'
import { ValidationDialog } from './ValidationDialog'
import {
  CommentDialog, GoToDialog, HyperlinkDialog, InsertCellsDialog, InsertFunctionDialog, MessageDialog, NamesDialog,
  PasteSpecialDialog, SizeDialog, SortDialog, UnhideSheetDialog
} from './MiscDialogs'

export function Dialogs(): React.JSX.Element | null {
  const d = useUi((s) => s.dialog)
  if (!d) return null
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
    default: return null
  }
}
