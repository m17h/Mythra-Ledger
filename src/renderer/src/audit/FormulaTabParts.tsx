/** The Formulas tab's Defined Names and Formula Auditing buttons. */
import { ArrowDownRight, ArrowUpLeft, Eraser, Eye, ListPlus, SearchCheck, Tag, TextCursorInput, TriangleAlert } from 'lucide-react'
import { RButton, RDropdown, RSplit, RStack } from '../toolbar/controls'
import { useDoc } from '../state/doc'
import type { MenuItem } from '../state/ui'
import { cellRefText, useAudit } from './state'

export function NameButtons(): React.JSX.Element {
  const use = (): MenuItem[] => {
    const { workbook, activeSheetId } = useDoc.getState()
    const names = workbook.names.filter((n) => !n.hidden).filter((n) => !n.scopeSheetId || n.scopeSheetId === activeSheetId).sort((a, b) => a.name.localeCompare(b.name))
    return [
      ...(names.length ? names.slice(0, 30).map((n) => ({ label: n.name, command: 'formulas.useName', arg: n.name })) : [{ label: 'No names defined', disabled: true }]),
      { separator: true },
      { label: 'Paste Name…', command: 'formulas.pasteName', shortcut: 'F3', disabled: !names.length }
    ]
  }
  return (
    <RStack>
      <RButton icon={Tag} label="Define Name" command="formulas.defineName" showLabel />
      <RDropdown icon={TextCursorInput} label="Use in Formula" showLabel items={use} />
      <RButton icon={ListPlus} label="Create from Selection" command="formulas.createNames" showLabel />
    </RStack>
  )
}

export function AuditButtons(): React.JSX.Element {
  const errors = (): MenuItem[] => {
    const { circular } = useAudit.getState()
    return [
      { label: 'Error Checking…', command: 'formulas.errorChecking' },
      { label: 'Trace Error', command: 'formulas.traceError' },
      circular.length
        ? { label: 'Circular References', submenu: circular.slice(0, 20).map((c) => ({ label: cellRefText(c), command: 'formulas.circular', arg: c })) }
        : { label: 'Circular References', disabled: true }
    ]
  }
  return (
    <>
      <RStack>
        <RButton icon={ArrowUpLeft} label="Trace Precedents" command="formulas.tracePrecedents" showLabel />
        <RButton icon={ArrowDownRight} label="Trace Dependents" command="formulas.traceDependents" showLabel />
        <RSplit icon={Eraser} label="Remove Arrows" command="formulas.removeArrows" showLabel items={() => [
          { label: 'Remove Arrows', command: 'formulas.removeArrows' },
          { label: 'Remove Precedent Arrows', command: 'formulas.removeArrows', arg: 'precedents' },
          { label: 'Remove Dependent Arrows', command: 'formulas.removeArrows', arg: 'dependents' }
        ]} />
      </RStack>
      <RStack>
        <RSplit icon={TriangleAlert} label="Error Checking" command="formulas.errorChecking" showLabel items={errors} />
        <RButton icon={SearchCheck} label="Evaluate Formula" command="formulas.evaluate" showLabel />
      </RStack>
    </>
  )
}

export function WatchButton(): React.JSX.Element {
  const open = useAudit((s) => s.watchOpen)
  return <RButton icon={Eye} label="Watch Window" command="formulas.watchWindow" active={open} large />
}
