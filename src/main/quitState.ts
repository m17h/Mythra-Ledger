/** Shared without importing the quit coordinator (which depends on file sessions). */
let pending = false
export const isQuitPending = (): boolean => pending
export function setQuitPending(value: boolean): void { pending = value }

/**
 * What to run instead of a plain app.quit() once every document has agreed to close
 * (e.g. installing a downloaded update and relaunching). Cleared if the quit is cancelled.
 */
let approvedQuitAction: (() => void) | undefined
export function setApprovedQuitAction(action: (() => void) | undefined): void { approvedQuitAction = action }
export function takeApprovedQuitAction(): (() => void) | undefined {
  const action = approvedQuitAction
  approvedQuitAction = undefined
  return action
}
