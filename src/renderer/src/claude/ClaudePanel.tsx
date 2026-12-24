import { useEffect, useRef, useState, type JSX } from 'react'
import { countText, momentText } from '@core/format'
import Markdown from 'react-markdown'
import remarkGfm from 'remark-gfm'
import { ArrowUp, Check, ChevronDown, Clock3, ExternalLink, ListPlus, LoaderCircle, Plus, Settings2, Square, Table2, X } from 'lucide-react'
import type { ClaudeSettings, ClaudeStatus, SessionSummary } from '@core/api/protocol'
import { CLAUDE_EFFORTS, CLAUDE_MODELS, CLAUDE_POLICY_NOTICE, CLAUDE_POLICY_URL, DEFAULT_CLAUDE_EFFORT, DEFAULT_CLAUDE_MODEL, type ClaudeEffort, type ClaudeModel } from '@core/api/protocol'
import { useUi } from '@renderer/state/ui'
import { useDoc } from '@renderer/state/doc'
import { isEncrypted } from '@renderer/files/lock'
import { ClaudeLogo } from './ClaudeLogo'
import { chatSteps, hasSteps } from '../automate/chatSteps'
import { freeName } from '../automate/library'
import { ensureChatBridge, useChat, type ToolCard } from './chat'
import { jumpToRange, liveContext, liveContextAsync } from './executor'
import './claude.css'
import { resolveApproval, useApprovals } from './approvals'
import { Exit, usePresentList } from '@renderer/motion/Exit'
import { motionState } from '@renderer/motion/presence'

const suggestions = ['Build a monthly budget', 'Clean up this data', 'Explain the formulas in my selection', 'Make a chart of my selection']
const defaultSettings: ClaudeSettings = { model: DEFAULT_CLAUDE_MODEL, effort: DEFAULT_CLAUDE_EFFORT, allowWeb: false, allowLocalTools: false, cliPath: '', hasApiKey: false }
const short = (value: unknown, limit = 100): string => { const text = typeof value === 'string' ? value : JSON.stringify(value); return text?.length > limit ? text.slice(0, limit) + '…' : text ?? '' }

function saveAsAction(calls: readonly ToolCard[]): void {
  const { steps, cannot } = chatSteps(calls)
  useUi.getState().openDialog({ type: 'actionEditor', place: 'workbook', draft: { name: freeName('Action 1', 'workbook'), steps }, ...(cannot.length ? { cannot } : {}) })
}

function Tool({ call }: { call: ToolCard }): JSX.Element {
  const range = typeof call.result?.range === 'string' ? call.result.range : typeof call.args.range === 'string' ? call.args.range : undefined
  const sheet = typeof call.result?.sheet === 'string' ? call.result.sheet : typeof call.args.sheet === 'string' ? call.args.sheet : undefined
  return <details className={`claude-tool ${call.error ? 'claude-tool-error' : ''}`}>
    <summary>{call.done ? call.error ? <X size={13} /> : <Check size={13} /> : <LoaderCircle className="claude-spin" size={13} />}<span>{call.tool.replaceAll('_', ' ')}</span><small>{range ?? short(call.args, 35)}</small><ChevronDown size={12} /></summary>
    <div className="claude-tool-body"><div className="claude-tool-label">Arguments</div><pre>{JSON.stringify(call.args, null, 2)}</pre>{call.error ? <p role="alert">{call.error}</p> : call.done ? <><div className="claude-tool-label">Result</div><pre>{short(JSON.stringify(call.result, null, 2), 6000)}</pre></> : <p>Waiting for workbook…</p>}
      {range && <button className="claude-jump" onClick={() => { try { jumpToRange(sheet ?? String(liveContext().sheet), range) } catch (e) { useChat.setState({ error: String(e) }) } }}><Table2 size={13} /> Jump to {sheet ? `${sheet}!` : ''}{range}</button>}
    </div>
  </details>
}

export function ClaudePanel(): JSX.Element {
  const chat = useChat()
  const visible = useUi(s => s.showClaude)
  const encrypted = useDoc((s) => isEncrypted(s.workbook))
  const approvals = useApprovals(s => s.items)
  // Resolved/expired approval cards collapse out instead of vanishing.
  const approvalCards = usePresentList(approvals, a => a.id)
  const [input, setInput] = useState('')
  const [settings, setSettings] = useState<ClaudeSettings>(defaultSettings)
  const [status, setStatus] = useState<ClaudeStatus | null>(null)
  const [showSettings, setShowSettings] = useState(false)
  const [showHistory, setShowHistory] = useState(false)
  const [history, setHistory] = useState<SessionSummary[]>([])
  const [apiKey, setApiKey] = useState('')
  const [cliPath, setCliPath] = useState('')
  const [saving, setSaving] = useState(false)
  const bottom = useRef<HTMLDivElement>(null)
  const textarea = useRef<HTMLTextAreaElement>(null)
  const composing = useRef(false)
  const ready = Boolean(window.api?.claude?.send)
  const report = (err: unknown) => useChat.setState({ error: err instanceof Error ? err.message : String(err) })
  const openLink = (url?: string) => { if (url && /^https?:\/\//i.test(url)) void window.api.claude.openLink(url).catch(report) }
  const refreshStatus = () => window.api.claude.status().then(setStatus).catch(report)
  useEffect(() => {
    ensureChatBridge()
    if (!ready) return
    void window.api.claude.settings().then(s => { setSettings(s); setCliPath(s.cliPath) }).catch(report)
    void refreshStatus()
  }, [])
  useEffect(() => { if (visible) bottom.current?.scrollIntoView({ block: 'end' }) }, [chat.messages, chat.busy, visible])
  // The dock stays mounted while hidden. A focus command can arrive before
  // React reveals it (or before the first mount), when focus() is a no-op.
  useEffect(() => {
    if (!visible) return
    const frame = requestAnimationFrame(() => textarea.current?.focus())
    return () => cancelAnimationFrame(frame)
  }, [visible])
  // UI commands ("Ask Claude", "New chat") from the ribbon, menu and shortcuts.
  const newChatRef = useRef<() => Promise<void>>(async () => {})
  useEffect(() => {
    const onCommand = (e: Event) => {
      const kind = (e as CustomEvent<{ kind?: string }>).detail?.kind
      if (kind === 'newChat') void newChatRef.current()
      else if (kind === 'focus') requestAnimationFrame(() => { if (useUi.getState().showClaude) textarea.current?.focus() })
    }
    window.addEventListener('cellar:claude', onCommand)
    return () => window.removeEventListener('cellar:claude', onCommand)
  }, [])
  async function send(text = input): Promise<void> {
    if (!text.trim() || useChat.getState().busy || saving || !ready || status?.ready === false) return
    useChat.getState().append({ id: crypto.randomUUID(), role: 'user', text: text.trim() })
    setInput(''); useChat.setState({ busy: true })
    try { await window.api.claude.send({ text: text.trim(), context: await liveContextAsync() }) } catch (err) { report(err); useChat.setState({ busy: false }) }
    if (useUi.getState().showClaude) textarea.current?.focus()
  }
  async function signIn(): Promise<void> { try { await window.api.claude.login() } catch (err) { report(err) } }
  async function saveSettings(patch: Partial<ClaudeSettings> & { apiKey?: string }): Promise<void> {
    setSaving(true)
    try { const next = await window.api.claude.updateSettings(patch); setSettings(next); setApiKey(''); await refreshStatus() } catch (err) { report(err) } finally { setSaving(false) }
  }
  async function newChat(): Promise<void> {
    try { await window.api.claude.newChat(); chat.reset(); setShowHistory(false); if (useUi.getState().showClaude) textarea.current?.focus() } catch (err) { report(err) }
  }
  newChatRef.current = newChat
  async function toggleHistory(): Promise<void> {
    setShowHistory(!showHistory)
    if (!showHistory) try { setHistory(await window.api.claude.history()) } catch (err) { report(err) }
  }
  async function resume(id: string): Promise<void> {
    try { const messages = await window.api.claude.resume(id); chat.reset(messages); useChat.setState({ sessionId: id }); setShowHistory(false) } catch (err) { report(err) }
  }
  const editing = chat.messages.some(m => m.tools?.some(t => !t.done && !['read_range', 'find', 'get_selection', 'get_workbook_overview', 'evaluate_formula', 'trace_formula', 'go_to_special'].includes(t.tool)))
  return <section className="claude-panel" aria-label="Spreadsheet assistant">
    <header className="claude-header"><div className="claude-title"><span className="claude-mark"><ClaudeLogo size={19} /></span><div><strong>Claude</strong><span>Workbook assistant</span></div></div><div className="claude-actions">
      <button title="Chat history" aria-label="Chat history" aria-expanded={showHistory} disabled={!ready || chat.busy} onClick={() => void toggleHistory()}><Clock3 size={16} /></button>
      <button title="New chat" aria-label="New chat" disabled={!ready} onClick={() => void newChat()}><Plus size={18} /></button>
      <button title="Assistant settings" aria-label="Assistant settings" aria-expanded={showSettings} disabled={!ready} onClick={() => { setShowSettings(!showSettings); setApiKey(''); setCliPath(settings.cliPath) }}><Settings2 size={16} /></button>
      <button title="Close panel (your chat stays open)" aria-label="Close Claude panel" onClick={() => useUi.getState().set({ showClaude: false })}><X size={17} /></button>
    </div></header>
    <div className="claude-toolbar"><span className={`claude-status-dot ${status?.ready ? 'claude-connected' : ''}`} /><span title={status?.message}>{!ready ? 'Desktop connection unavailable' : !status ? 'Checking connection…' : status.auth === 'api-key' ? 'API credentials' : status.auth === 'claude-code' ? 'Claude Code · signed in' : status.auth === 'missing' ? 'Setup needed' : 'Connection not verified'}</span><select aria-label="Claude model" title="Model" value={settings.model} disabled={chat.busy || saving || !ready} onChange={e => void saveSettings({ model: e.target.value as ClaudeModel })}>{CLAUDE_MODELS.map(m => <option key={m.id} value={m.id}>{m.label}</option>)}</select><select className="claude-effort" aria-label="Reasoning effort" title="Reasoning effort" value={settings.effort} disabled={chat.busy || saving || !ready} onChange={e => void saveSettings({ effort: e.target.value as ClaudeEffort })}>{CLAUDE_EFFORTS.map(x => <option key={x.id} value={x.id}>{x.label} effort</option>)}</select></div>
    <Exit>{showSettings && <div className="claude-settings" data-motion="drawer" data-state="open"><div className="claude-section-title"><strong>Assistant settings</strong><button aria-label="Close settings" onClick={() => { setShowSettings(false); setApiKey('') }}><X size={15} /></button></div>
      <label className="claude-toggle"><input type="checkbox" checked={settings.allowWeb} disabled={saving || chat.busy} onChange={e => void saveSettings({ allowWeb: e.target.checked })} /><span>Allow web search & fetch<small>Workbook contents are not sent to websites unless you ask.</small></span></label>
      <label className="claude-toggle"><input type="checkbox" checked={settings.allowLocalTools} disabled={saving || chat.busy} onChange={e => { if (!e.target.checked || window.confirm('Local tools can read and change files and run shell commands with your OS permissions. Only enable this for trusted requests. Enable local tools?')) void saveSettings({ allowLocalTools: e.target.checked }) }} /><span>Advanced: allow local tools<small className="claude-warning">Can read/write your files and execute commands. Not a sandbox.</small></span></label>
      <label>Claude executable override<input value={cliPath} onChange={e => setCliPath(e.target.value)} placeholder="Automatic (your installed Claude Code)" spellCheck={false} /></label>
      <small>{status?.cliPath ? <>Using {status.cliSource === 'installed' ? 'your installed Claude Code' : status.cliSource === 'custom' ? 'the Claude Code you chose' : 'the Claude Code bundled with Mythra Ledger'}: <code>{status.cliPath}</code></> : 'Claude Code not found yet.'}</small>
      <label>Optional: your own Anthropic API key<input type="password" autoComplete="off" value={apiKey} onChange={e => setApiKey(e.target.value)} placeholder={settings.hasApiKey ? 'Key configured — enter to replace' : 'sk-ant-…'} /></label>
      <small>{status?.secureStorage ? 'API key encrypted with your operating system’s secure storage.' : 'Secure storage unavailable: new keys stay in memory only until Mythra Ledger quits.'} Only needed if you prefer API billing instead of your Claude subscription. Settings changes restart the agent, preserving chat history.</small>
      <small>When you send a message, selected workbook context goes to your configured AI provider. Claude Code saves chat and tool history locally.</small>
      <div className="claude-settings-buttons"><button className="claude-primary" disabled={saving || chat.busy} onClick={() => void saveSettings({ cliPath, ...(apiKey.trim() ? { apiKey } : {}) })}>{saving ? 'Saving…' : 'Save settings'}</button>{settings.hasApiKey && <button disabled={saving || chat.busy} onClick={() => void saveSettings({ apiKey: '' })}>Remove stored key</button>}<button onClick={() => void signIn()}>Sign in with Claude Code</button><button onClick={() => void refreshStatus()}>Check connection</button></div>
      <p className="claude-policy">{CLAUDE_POLICY_NOTICE} <a href={CLAUDE_POLICY_URL} onClick={e => { e.preventDefault(); openLink(CLAUDE_POLICY_URL) }}>Read policy <ExternalLink size={11} /></a></p>
    </div>}</Exit>
    <Exit>{showHistory && <div className="claude-history" data-motion="drawer" data-state="open"><strong>Recent chats</strong><p>Chats remember conversations, not workbook versions. Resuming operates on the current workbook.</p>{history.length ? history.map(s => <button key={s.id} onClick={() => void resume(s.id)}><span>{s.title}</span><small>{momentText(new Date(s.updatedAt), false)}</small></button>) : <p>No saved chats yet.</p>}</div>}</Exit>
    <div className="claude-messages" role="log" aria-label="Chat messages" aria-live="polite" aria-busy={chat.busy}>
      {!chat.messages.length && <div className="claude-empty"><div className="claude-empty-grid" aria-hidden="true"><span>ƒx</span><i /><i /><i /><i /><i /></div><h2>Work through it together.</h2><p>Ask Claude to build, explain, or tidy your workbook. Every edit is visible and undoable.</p><div className="claude-suggestions">{suggestions.map(s => <button key={s} disabled={chat.busy || !ready || status?.ready === false} onClick={() => void send(s)}>{s}<ArrowUp size={14} /></button>)}</div></div>}
      {status?.ready === false && <div className="claude-setup"><strong>Connect your assistant</strong><p>{status.message}</p><div className="claude-settings-buttons"><button className="claude-primary" onClick={() => void signIn()}>Sign in with Claude Code</button><button onClick={() => void refreshStatus()}>I’ve signed in — check again</button><button onClick={() => setShowSettings(true)}>Other options</button></div><small>Opens a terminal running <code>claude auth login</code>. Sign-in happens in Claude Code and Anthropic’s own page; Mythra Ledger never sees your credentials.</small></div>}
      {chat.messages.map(m => <article key={m.id} className={`claude-message claude-message-${m.role}`}><div className="claude-message-author">{m.role === 'user' ? 'You' : 'Claude'}</div>{m.thinking && <details className="claude-thinking"><summary>Thinking</summary><p>{m.thinking}</p></details>}{m.text && <div className="claude-markdown"><Markdown remarkPlugins={[remarkGfm]} components={{ a: ({ href, children }) => <a href={href} onClick={e => { e.preventDefault(); openLink(href) }}>{children}</a>, img: ({ alt }) => <span>[Image: {alt ?? 'external image'}]</span> }}>{m.text}</Markdown></div>}{m.tools?.map(t => <Tool key={t.id} call={t} />)}{m.tools && !chat.busy && hasSteps(m.tools) && <button className="claude-save-action" title="Keep these steps, to run them again without Claude" onClick={() => saveAsAction(m.tools!)}><ListPlus size={13} /> Save as Action…</button>}</article>)}
      {chat.busy && <div className="claude-working"><LoaderCircle size={13} className="claude-spin" />{editing ? 'Claude is editing…' : 'Claude is working…'}</div>}
      {chat.error && <div className="claude-error" role="alert"><button aria-label="Dismiss error" onClick={() => useChat.setState({ error: '' })}><X size={13} /></button>{chat.error}</div>}<div ref={bottom} />
    </div>
    <footer className="claude-footer">{encrypted && <p className="claude-unsaved">This workbook is encrypted, so the chat is not kept in the history.</p>}{approvalCards.map(({ item: a, closing }) => <div className="claude-approval" key={a.id} role="alert" data-motion="drawer" data-state={motionState(closing)} inert={closing} style={{ maxHeight: 600 }}><strong>Allow this workbook change?</strong><p>{a.description}</p><small>This may remove or replace existing contents. Approval expires after one minute. You can undo completed edits.</small><div><button onClick={() => resolveApproval(a.id, false)}>Decline</button><button className="claude-primary" onClick={() => resolveApproval(a.id, true)}>Allow change</button></div></div>)}<form className="claude-composer" onSubmit={e => { e.preventDefault(); void send() }}><textarea ref={textarea} aria-label="Message Claude" placeholder="Ask about your workbook…" value={input} rows={3} disabled={!ready} onChange={e => setInput(e.target.value)} onCompositionStart={() => { composing.current = true }} onCompositionEnd={() => { composing.current = false }} onKeyDown={e => { if (e.key === 'Enter' && !e.shiftKey && !e.nativeEvent.isComposing && !composing.current && e.keyCode !== 229) { e.preventDefault(); void send() } }} /><div className="claude-composer-bottom"><span>{chat.busy ? 'You can stop at any time' : 'Enter to send · Shift+Enter for a new line'}</span>{chat.busy ? <button type="button" className="claude-stop" aria-label="Stop Claude" onClick={() => void window.api.claude.interrupt().catch(report)}><Square size={13} fill="currentColor" /> Stop</button> : <button type="submit" className="claude-send" title="Send message" aria-label="Send message" disabled={!input.trim() || !ready || status?.ready === false}><ArrowUp size={17} /></button>}</div></form>
      <div className="claude-footnote"><span>Check important results. Undo any edit.</span>{chat.cost > 0 && <span title={`${countText(chat.inputTokens)} input · ${countText(chat.outputTokens)} output tokens. SDK estimated cost; not a subscription invoice.`}>${chat.cost.toFixed(4)} estimated</span>}</div>
      {status?.auth === 'claude-code' && <button className="claude-policy-link" onClick={() => setShowSettings(true)}>Using your Claude Code sign-in · usage terms</button>}
    </footer>
  </section>
}
