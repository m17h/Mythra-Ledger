/** Shared without importing the quit coordinator (which depends on file sessions). */
let pending = false
export const isQuitPending = (): boolean => pending
export function setQuitPending(value: boolean): void { pending = value }
