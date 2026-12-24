import { encryptPackage } from './office'

/** The chunks of a file, encrypted when the document has a password. */
export async function sealed(chunks: Uint8Array[], password: string | undefined): Promise<Uint8Array[]> {
  if (password === undefined) return chunks
  const out: Uint8Array[] = []
  for await (const chunk of encryptPackage(chunks, password)) out.push(chunk)
  return out
}
