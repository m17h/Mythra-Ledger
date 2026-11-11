import { describe, expect, it } from 'vitest'
import { DEFAULTS, DEFAULT_QAT, clampMinutes, loadSettings, resolvedTheme } from './settings'
import { QAT_ITEMS, toggleQat } from '../toolbar/TitleBar'

const store = (value: unknown) => ({ getItem: () => (typeof value === 'string' ? value : JSON.stringify(value)) })

describe('settings', () => {
  it('defaults: light theme, AutoRecover every 2 minutes, the standard Quick Access Toolbar', () => {
    expect(loadSettings(store(null))).toEqual(DEFAULTS)
    expect(loadSettings(store('{bad json'))).toEqual(DEFAULTS)
    expect(DEFAULTS).toMatchObject({ theme: 'light', autoRecover: true, autoRecoverMinutes: 2 })
    expect(DEFAULT_QAT.every((id) => QAT_ITEMS[id])).toBe(true)
  })
  it('validates stored values', () => {
    const s = loadSettings(store({ theme: 'dark', qat: ['file.save', 3, 'file.save', 'edit.undo'], autoRecoverMinutes: 500, autoRecover: 'yes', reduceMotion: true }))
    expect(s.theme).toBe('dark')
    expect(s.qat).toEqual(['file.save', 'edit.undo'])
    expect(s.autoRecoverMinutes).toBe(120)
    expect(s.autoRecover).toBe(true)
    expect(s.reduceMotion).toBe(true)
    expect(loadSettings(store({ theme: 'purple' })).theme).toBe('light')
    expect(loadSettings(store({ theme: 'system' })).theme).toBe('system')
    expect(clampMinutes('0')).toBe(1)
    expect(clampMinutes('abc')).toBe(2)
    expect(clampMinutes(10.4)).toBe(10)
  })
  it('resolves explicit themes without consulting the OS', () => {
    expect(resolvedTheme('dark')).toBe('dark')
    expect(resolvedTheme('light')).toBe('light')
    expect(['light', 'dark']).toContain(resolvedTheme('system'))
  })
  it('toggles Quick Access Toolbar commands in Excel order', () => {
    expect(toggleQat('review.spelling', ['file.save', 'edit.undo'])).toEqual(['file.save', 'review.spelling', 'edit.undo'])
    expect(toggleQat('file.save', ['file.save', 'edit.undo'])).toEqual(['edit.undo'])
    expect(toggleQat('file.new', ['edit.find'])).toEqual(['file.new', 'edit.find'])
  })
})
