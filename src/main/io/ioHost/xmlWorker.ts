/**
 * io-host worker thread (built to out/main/ioXmlWorker.js): renders encoded cell blocks to
 * SpreadsheetML <row> XML. Input { id, jobs }, output { id, results } with the XML transferred.
 */
import { parentPort } from 'node:worker_threads'
import { toFileFormula } from '../../../core/engine/fileformat'
import { renderJob, type RenderJob } from '../../../core/io/save/assemble'

parentPort?.on('message', (msg: { id: number; jobs: RenderJob[] }) => {
  try {
    const results = msg.jobs.map(j => renderJob(j, toFileFormula))
    parentPort!.postMessage({ id: msg.id, results }, results.map(r => r.xml.buffer as ArrayBuffer))
  } catch (error) {
    parentPort!.postMessage({ id: msg.id, error: error instanceof Error ? error.message : String(error) })
  }
})
