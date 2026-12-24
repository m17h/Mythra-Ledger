import { describe, expect, it, vi } from 'vitest'
vi.mock('electron', () => ({ app: {}, ipcMain: {}, BrowserWindow: {} }))
import { parseMacDefaults, parseRegFile } from './region'

describe('regional settings of Windows', () => {
  it('reads the values of the key itself, with signs reg.exe escapes', () => {
    const text = '\ufeffWindows Registry Editor Version 5.00\r\n\r\n[HKEY_CURRENT_USER\\Control Panel\\International]\r\n"LocaleName"="de-DE"\r\n"sDecimal"=","\r\n"sThousand"="\u00a0"\r\n"sCurrency"="€"\r\n"sShortDate"="dd\\\\MM\\"yy"\r\n"n"=dword:00000001\r\n\r\n[HKEY_CURRENT_USER\\Control Panel\\International\\User Profile]\r\n"sDecimal"="x"\r\n'
    expect(parseRegFile(text)).toEqual({ LocaleName: 'de-DE', sDecimal: ',', sThousand: '\u00a0', sCurrency: '€', sShortDate: 'dd\\MM"yy' })
    expect(parseRegFile('')).toEqual({})
  })
})

describe('regional settings of macOS', () => {
  const plist = (body: string) => `<?xml version="1.0" encoding="UTF-8"?>\n<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">\n<plist version="1.0">\n<dict>\n${body}\n</dict>\n</plist>`
  it('reads the signs, dates, clock and week the user changed', () => {
    const text = plist(`<key>AppleFirstWeekday</key>\n\t<dict>\n\t\t<key>gregorian</key>\n\t\t<integer>2</integer>\n\t</dict>
      <key>AppleICUDateFormatStrings</key>\n<dict>\n<key>1</key>\n<string>y-MM-dd</string>\n<key>4</key><string>EEEE d &apos;x&apos; MMMM y</string>\n</dict>
      <key>AppleICUForce24HourTime</key>\n\t<true/>
      <key>AppleICUNumberSymbols</key>\n<dict>\n<key>0</key>\n<string>,</string>\n<key>1</key>\n<string>&#xa0;</string>\n<key>10</key><string>.</string>\n</dict>`)
    expect(parseMacDefaults(text)).toEqual({ decimal: ',', thousands: '\u00a0', shortDate: 'y-MM-dd', longDate: "EEEE d 'x' MMMM y", hours: 24, firstDay: 2 })
  })
  it('takes nothing from what it does not understand', () => {
    expect(parseMacDefaults('')).toEqual({})
    expect(parseMacDefaults(plist('<key>AppleICUNumberSymbols</key><string>x</string><key>AppleICUForce24HourTime</key><false/><key>Other</key><dict><key>0</key><string>,</string></dict>'))).toEqual({})
    expect(parseMacDefaults(plist('<key>AppleICUNumberSymbols</key><dict><key>0</key><string>ab</string><key>1</key><string>5</string></dict>'))).toEqual({})
    // One sign for both would make numbers unreadable.
    expect(parseMacDefaults(plist('<key>AppleICUNumberSymbols</key><dict><key>0</key><string>,</string><key>1</key><string>,</string></dict>'))).toEqual({ decimal: ',' })
  })
})
