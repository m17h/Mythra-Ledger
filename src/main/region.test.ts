import { describe, expect, it, vi } from 'vitest'
vi.mock('electron', () => ({ app: {}, ipcMain: {}, BrowserWindow: {} }))
import { parseRegFile } from './region'

describe('regional settings of Windows', () => {
  it('reads the values of the key itself, with signs reg.exe escapes', () => {
    const text = '\ufeffWindows Registry Editor Version 5.00\r\n\r\n[HKEY_CURRENT_USER\\Control Panel\\International]\r\n"LocaleName"="de-DE"\r\n"sDecimal"=","\r\n"sThousand"="\u00a0"\r\n"sCurrency"="€"\r\n"sShortDate"="dd\\\\MM\\"yy"\r\n"n"=dword:00000001\r\n\r\n[HKEY_CURRENT_USER\\Control Panel\\International\\User Profile]\r\n"sDecimal"="x"\r\n'
    expect(parseRegFile(text)).toEqual({ LocaleName: 'de-DE', sDecimal: ',', sThousand: '\u00a0', sCurrency: '€', sShortDate: 'dd\\MM"yy' })
    expect(parseRegFile('')).toEqual({})
  })
})
