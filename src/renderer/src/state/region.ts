/**
 * The user's region in this window: what the system says, changed by File > Options > Regional format. settings.ts calls
 * `applyRegion` when the preferences are read or changed; the document recalculates from state/doc.ts.
 */
import { regionOf, regionOfMac, regionOfWindows, setUserRegion, US, validTag, type MacSettings, type Region } from '@core/locale/region'

export interface RegionSetting {
  /** Language tag; empty: the setting of the system. */
  tag: string
  /** Own separators; absent: those of the region. */
  decimal?: string
  thousands?: string
}

interface System { tag: string; windows?: Record<string, string>; mac?: MacSettings }
const system = (): System | null => (globalThis as { api?: { region?: System | null } }).api?.region ?? null

/** The region a setting stands for. Without the app around it (tests, a plain browser) the system is the US form. */
export function regionFor(s: RegionSetting, sys: System | null = system()): Region {
  const own = { decimal: s.decimal || undefined, thousands: s.thousands || undefined }
  if (s.tag) return regionOf(s.tag, own)
  if (!sys) return own.decimal || own.thousands ? regionOf('en-US', own) : US
  if (sys.mac) return regionOfMac(sys.tag, sys.mac, own)
  if (!sys.windows) return regionOf(sys.tag, own)
  return regionOfWindows({ ...sys.windows, ...(own.decimal ? { sDecimal: own.decimal } : {}), ...(own.thousands ? { sThousand: own.thousands } : {}) }, sys.tag)
}

export function applyRegion(s: RegionSetting): void {
  try { setUserRegion(regionFor(s)) } catch { setUserRegion(US) }
}

/** One sign that can stand in a number without being read as something else. */
export const validSeparator = (c: string): boolean => c.length === 1 && !/[0-9A-Za-z+\-*/^&=<>"()[\]{}%#@!:$;\\?]/.test(c)

export function loadRegion(raw: unknown): RegionSetting {
  const r = (raw && typeof raw === 'object' ? raw : {}) as Record<string, unknown>
  const sign = (v: unknown) => (typeof v === 'string' && validSeparator(v) ? v : undefined)
  const decimal = sign(r.decimal), thousands = sign(r.thousands)
  return { tag: typeof r.tag === 'string' && r.tag && validTag(r.tag) ? r.tag : '', ...(decimal ? { decimal } : {}), ...(thousands && thousands !== decimal ? { thousands } : {}) }
}

export const REGIONS = [
  'en-US', 'en-GB', 'en-AU', 'en-CA', 'en-IE', 'en-IN', 'en-NZ', 'en-ZA', 'bg-BG', 'cs-CZ', 'da-DK', 'de-AT', 'de-CH', 'de-DE', 'el-GR', 'es-AR', 'es-ES', 'es-MX', 'et-EE', 'fi-FI',
  'fr-BE', 'fr-CA', 'fr-CH', 'fr-FR', 'hi-IN', 'hr-HR', 'hu-HU', 'id-ID', 'it-IT', 'ja-JP', 'ko-KR', 'lt-LT', 'lv-LV', 'nb-NO', 'nl-BE', 'nl-NL', 'pl-PL', 'pt-BR', 'pt-PT', 'ro-RO', 'ru-RU', 'sk-SK',
  'sl-SI', 'sv-SE', 'tr-TR', 'uk-UA', 'vi-VN', 'zh-CN', 'zh-TW'
]
/** "German (Germany)". */
export function regionName(tag: string): string {
  try { return new Intl.DisplayNames('en', { type: 'language', languageDisplay: 'standard' }).of(tag) ?? tag } catch { return tag }
}
export const systemRegionName = (): string => { const s = system(); return regionName(s?.windows?.LocaleName || s?.tag || 'en-US') }
