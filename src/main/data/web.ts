/**
 * Reading a web address for a document. Only http and https, a few redirects, no cookies, no
 * credentials, nothing in the request about the user or the workbook. Addresses on this computer or
 * the local network need a grant of their own; the check is made on the address really connected to.
 */
import { lookup as dnsLookup } from 'node:dns'
import http from 'node:http'
import https from 'node:https'
import { BlockList, isIP } from 'node:net'
import tls from 'node:tls'
import { createBrotliDecompress, createGunzip, createInflate } from 'node:zlib'
import type { Readable } from 'node:stream'
import type { DataFailure, WebReply } from '../../shared/dataSources'
import { webHost } from '../../shared/dataSources'

export class DataError extends Error {
  constructor(readonly failure: DataFailure, message: string) { super(message) }
}

const inside = new BlockList()
for (const [net, bits] of [['0.0.0.0', 8], ['10.0.0.0', 8], ['100.64.0.0', 10], ['127.0.0.0', 8], ['169.254.0.0', 16], ['172.16.0.0', 12], ['192.0.0.0', 24], ['192.168.0.0', 16], ['198.18.0.0', 15], ['224.0.0.0', 4], ['240.0.0.0', 4]] as const) inside.addSubnet(net, bits)
for (const [net, bits] of [['::', 127], ['fc00::', 7], ['fe80::', 10], ['ff00::', 8], ['fec0::', 10]] as const) inside.addSubnet(net, bits, 'ipv6')

/** This computer, the local network, or anything else that is not a public address. */
export function isLocalAddress(ip: string): boolean {
  const mapped = /^::ffff:(\d+\.\d+\.\d+\.\d+)$/i.exec(ip)?.[1]
  if (mapped) return inside.check(mapped)
  const v = isIP(ip)
  if (v === 4) return inside.check(ip)
  // An IPv4 address inside an IPv6 one (mapped in hex, NAT64, 6to4): judged by nobody, so not trusted.
  if (v === 6) return inside.check(ip, 'ipv6') || /^(?:::ffff:|64:ff9b:|2002:)/i.test(ip)
  return true
}

export interface WebOptions {
  /** What the document may read: 'web' for a public address, 'local' for any. */
  granted(host: string): 'no' | 'web' | 'local'
  maxBytes: number
  timeoutMs: number
  accept?: string
  signal?: AbortSignal
}

const MAX_REDIRECTS = 5
export const MAX_URL = 2048
/** Says that a program asks, not who uses it. */
const AGENT = 'Mozilla/5.0 (compatible; Spreadsheet)'

let roots: string[] | undefined
/** The certificates of the operating system too: company networks often have their own. */
function certificates(): string[] {
  if (roots) return roots
  const more = (tls as unknown as { getCACertificates?: (type: string) => string[] }).getCACertificates
  try { roots = [...new Set([...tls.rootCertificates, ...(more?.('system') ?? [])])] } catch { roots = [...tls.rootCertificates] }
  return roots
}

const LOCAL = 'This address is on this computer or your local network.'

function checked(text: string): URL {
  let url: URL
  try { url = new URL(text) } catch { throw new DataError('refused', 'This is not a web address.') }
  if (url.protocol !== 'http:' && url.protocol !== 'https:') throw new DataError('refused', 'Only addresses that start with http:// or https:// can be read.')
  if (url.username || url.password) throw new DataError('refused', 'Addresses with a user name or password in them are not read.')
  if (url.href.length > MAX_URL * 4) throw new DataError('refused', 'This web address is too long.')
  return url
}

export async function readWeb(address: string, o: WebOptions): Promise<WebReply> {
  let url = checked(address)
  const signal = AbortSignal.any([AbortSignal.timeout(o.timeoutMs), ...(o.signal ? [o.signal] : [])])
  for (let hop = 0; ; hop++) {
    const may = o.granted(webHost(url.href)!)
    // The first address needs a grant; where it sends us on needs one only on the local network.
    if (hop === 0 && may === 'no') throw new DataError('refused', `Reading from ${url.host} was not allowed.`)
    const r = await once(url, may === 'local', o, signal)
    if (!('to' in r)) return r
    if (hop >= MAX_REDIRECTS) throw new DataError('failed', 'The web address sends the request on too many times.')
    const next = checked(new URL(r.to, url).href)
    if (url.protocol === 'https:' && next.protocol === 'http:') throw new DataError('refused', 'The web address sends the request on to one that is not secure.')
    url = next
  }
}

function once(url: URL, local: boolean, o: WebOptions, signal: AbortSignal): Promise<WebReply | { to: string }> {
  return new Promise((resolve, reject) => {
    const failed = (e: unknown) => {
      if (e instanceof DataError) return reject(e)
      if (o.signal?.aborted) return reject(new DataError('cancelled', 'Cancelled.'))
      if (signal.aborted) return reject(new DataError('timeout', `${url.host} did not answer in time.`))
      const code = (e as { code?: string })?.code ?? ''
      reject(new DataError(/^(ENOTFOUND|EAI_AGAIN|ENETUNREACH|EHOSTUNREACH|ENETDOWN)$/.test(code) ? 'offline' : 'failed', code === 'ENOTFOUND' ? `${url.host} was not found.` : code === 'ECONNREFUSED' ? `${url.host} refused the connection.` : /CERT|SSL|TLS/.test(code) ? `The certificate of ${url.host} is not valid, so nothing was read.` : `${url.host} could not be read${code ? ` (${code})` : ''}.`))
    }
    const host = url.hostname.replace(/^\[|\]$/g, '')
    if (signal.aborted) return failed(signal.reason)
    if (!local && isIP(host) && isLocalAddress(host)) return reject(new DataError('local', LOCAL))
    const lookup: typeof dnsLookup = ((name: string, options: object, done: (e: Error | null, address?: unknown, family?: number) => void) => {
      dnsLookup(name, { ...options, all: true }, (e, list) => {
        if (e) return done(e)
        if (!local && list.some((a) => isLocalAddress(a.address))) return done(new DataError('local', LOCAL))
        if ((options as { all?: boolean }).all) return done(null, list)
        done(null, list[0].address, list[0].family)
      })
    }) as never
    const secure = url.protocol === 'https:'
    const req = (secure ? https : http).request(url, {
      method: 'GET', agent: false, lookup, signal, ...(secure ? { ca: certificates(), minVersion: 'TLSv1.2' as const } : {}),
      headers: { 'user-agent': AGENT, accept: o.accept ?? '*/*', 'accept-encoding': 'gzip, deflate, br', connection: 'close' }
    }, (res) => {
      const status = res.statusCode ?? 0
      if (status >= 300 && status < 400 && res.headers.location) { res.destroy(); return resolve({ to: res.headers.location }) }
      if (status < 200 || status >= 300) { res.destroy(); return reject(new DataError('status', `${url.host} answered with error ${status}${status === 401 || status === 403 ? ' (it asks for a sign-in)' : status === 404 ? ' (not found)' : ''}.`)) }
      if (Number(res.headers['content-length']) > o.maxBytes) { res.destroy(); return reject(new DataError('tooBig', 'The answer is too big.')) }
      const packed = res.headers['content-encoding']?.toLowerCase()
      let body: Readable = res
      if (packed === 'gzip' || packed === 'x-gzip') body = res.pipe(createGunzip())
      else if (packed === 'deflate') body = res.pipe(createInflate())
      else if (packed === 'br') body = res.pipe(createBrotliDecompress())
      const chunks: Buffer[] = []
      let size = 0
      body.on('data', (c: Buffer) => {
        if ((size += c.length) > o.maxBytes) { res.destroy(); body.destroy(); reject(new DataError('tooBig', 'The answer is too big.')) } else chunks.push(c)
      })
      body.on('end', () => resolve({ url: url.href, status, type: String(res.headers['content-type'] ?? ''), bytes: new Uint8Array(Buffer.concat(chunks)) }))
      res.on('aborted', () => failed({ code: 'ECONNRESET' }))
      res.on('error', failed)
      body.on('error', failed)
    })
    req.on('error', failed)
    req.end()
  })
}
