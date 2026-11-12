export type SmokeRequest = { type: 'ping' } | { type: 'shared'; buffer: SharedArrayBuffer } | { type: 'transfer'; buffer: ArrayBuffer }
export interface SmokeResponse { crossOriginIsolated: boolean; value: number; buffer?: ArrayBuffer }
