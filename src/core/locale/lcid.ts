/** Language ids of Windows, as format codes name them ([$-407]), and the language tags they stand for. */
const TAGS: Record<number, string> = {
  0x401: 'ar-SA', 0x402: 'bg-BG', 0x403: 'ca-ES', 0x404: 'zh-TW', 0x405: 'cs-CZ', 0x406: 'da-DK', 0x407: 'de-DE', 0x408: 'el-GR', 0x409: 'en-US', 0x40a: 'es-ES', 0x40b: 'fi-FI', 0x40c: 'fr-FR',
  0x40d: 'he-IL', 0x40e: 'hu-HU', 0x40f: 'is-IS', 0x410: 'it-IT', 0x411: 'ja-JP', 0x412: 'ko-KR', 0x413: 'nl-NL', 0x414: 'nb-NO', 0x415: 'pl-PL', 0x416: 'pt-BR', 0x418: 'ro-RO', 0x419: 'ru-RU',
  0x41a: 'hr-HR', 0x41b: 'sk-SK', 0x41c: 'sq-AL', 0x41d: 'sv-SE', 0x41e: 'th-TH', 0x41f: 'tr-TR', 0x420: 'ur-PK', 0x421: 'id-ID', 0x422: 'uk-UA', 0x423: 'be-BY', 0x424: 'sl-SI', 0x425: 'et-EE',
  0x426: 'lv-LV', 0x427: 'lt-LT', 0x429: 'fa-IR', 0x42a: 'vi-VN', 0x42b: 'hy-AM', 0x42d: 'eu-ES', 0x42f: 'mk-MK', 0x436: 'af-ZA', 0x437: 'ka-GE', 0x439: 'hi-IN', 0x43e: 'ms-MY', 0x43f: 'kk-KZ',
  0x445: 'bn-IN', 0x449: 'ta-IN', 0x44a: 'te-IN', 0x452: 'cy-GB', 0x456: 'gl-ES', 0x804: 'zh-CN', 0x807: 'de-CH', 0x809: 'en-GB', 0x80a: 'es-MX', 0x80c: 'fr-BE', 0x810: 'it-CH', 0x813: 'nl-BE',
  0x814: 'nn-NO', 0x816: 'pt-PT', 0x81a: 'sr-Latn-RS', 0x81d: 'sv-FI', 0x83c: 'ga-IE', 0xc01: 'ar-EG', 0xc04: 'zh-HK', 0xc07: 'de-AT', 0xc09: 'en-AU', 0xc0a: 'es-ES', 0xc0c: 'fr-CA', 0xc1a: 'sr-Cyrl-RS',
  0x1004: 'zh-SG', 0x1007: 'de-LU', 0x1009: 'en-CA', 0x100a: 'es-GT', 0x100c: 'fr-CH', 0x1407: 'de-LI', 0x1409: 'en-NZ', 0x140a: 'es-CR', 0x140c: 'fr-LU', 0x1809: 'en-IE', 0x180a: 'es-PA', 0x1c09: 'en-ZA',
  0x1c0a: 'es-DO', 0x200a: 'es-VE', 0x240a: 'es-CO', 0x241a: 'sr-Latn-RS', 0x280a: 'es-PE', 0x281a: 'sr-Cyrl-RS', 0x2c0a: 'es-AR', 0x300a: 'es-EC', 0x340a: 'es-CL', 0x3409: 'en-PH', 0x3801: 'ar-AE',
  0x380a: 'es-UY', 0x3c0a: 'es-PY', 0x4009: 'en-IN', 0x400a: 'es-BO', 0x4409: 'en-MY', 0x440a: 'es-SV', 0x4809: 'en-SG', 0x480a: 'es-HN', 0x4c0a: 'es-NI', 0x500a: 'es-PR', 0x540a: 'es-US'
}

/**
 * The language tag of the part after the dash in [$€-407]: hexadecimal, with digits for the numerals and the calendar
 * in front of the last four, or a tag as newer versions write it ("de-DE"). Undefined when it is unknown.
 */
export function tagOfLcid(id: string): string | undefined {
  const text = id.split(',')[0].trim()
  if (/^[0-9a-f]{1,8}$/i.test(text)) return TAGS[parseInt(text, 16) & 0xffff]
  if (!/^[a-z]{2,3}(-[a-z0-9]{2,8})*$/i.test(text)) return undefined
  try { return Intl.DateTimeFormat.supportedLocalesOf(text)[0] } catch { return undefined }
}
