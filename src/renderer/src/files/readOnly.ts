/** Workbooks opened read-only: they can be edited, but saved only under another name. */
import type { Workbook } from '@core/model/workbook'
import { passwordProof, proves, WRONG_PASSWORD } from '@core/crypto/passwords'
import { useUi } from '../state/ui'
import { useDoc } from '../state/doc'

const readOnly = new WeakSet<Workbook>()
export const isReadOnly = (wb: Workbook): boolean => readOnly.has(wb)
export function openReadOnly(wb: Workbook): void {
  readOnly.add(wb)
  useDoc.setState((s) => ({ version: s.version + 1 }))
}
/** Saved under its own name: it is an ordinary workbook from here on. */
export const clearReadOnly = (wb: Workbook): void => void readOnly.delete(wb)

/** Once a file is open: a password to modify, or the author's advice to open it read-only. */
export async function askReadOnly(wb: Workbook, name: string): Promise<void> {
  const f = wb.props.fileSharing, ui = useUi.getState()
  if (!f || useDoc.getState().workbook !== wb) return
  if (f.password) {
    const by = f.userName ? ` by ${f.userName}` : ''
    await new Promise<void>((resolve) => ui.openDialog({
      type: 'password', title: 'Password', okLabel: 'OK', other: 'Read Only',
      message: `“${name}” is reserved${by}. Enter the password for write access, or open it read-only.`,
      submit: async (pw) => {
        if (!proves(f.password!, await passwordProof(f.password!, pw))) throw new Error(WRONG_PASSWORD)
        resolve()
      },
      onCancel: () => { openReadOnly(wb); resolve() }
    }))
  } else if (f.readOnlyRecommended) {
    const b = await ui.showMessage('Mythra Ledger', `The author would like you to open “${name}” as read-only, unless you need to make changes. Open as read-only?`, ['Yes', 'No'])
    if (b !== 'No') openReadOnly(wb)
  }
}
