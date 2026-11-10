/** Keep keyboard focus inside blocking dialogs without interfering with inputs. */
export function trapTabKey(e: { key: string; shiftKey: boolean; preventDefault(): void }, root: HTMLElement): void {
  if (e.key !== 'Tab') return
  const controls = [...root.querySelectorAll<HTMLElement>('button, input, select, textarea, a[href], [tabindex]')]
    .filter((el) => el.tabIndex >= 0 && !el.matches(':disabled') && el.getClientRects().length > 0)
  const first = controls[0]
  const last = controls[controls.length - 1]
  if (!first) {
    e.preventDefault()
    return
  }
  if (e.shiftKey && document.activeElement === first) {
    e.preventDefault()
    last.focus()
  } else if (!e.shiftKey && document.activeElement === last) {
    e.preventDefault()
    first.focus()
  }
}
