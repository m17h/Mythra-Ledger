/** A resolution query stops matching on monitor/scale changes; replace it and own its cleanup. */
export function watchDpr(changed: () => void): () => void {
  let off = () => {}
  const listen = () => {
    const query = window.matchMedia(`(resolution: ${window.devicePixelRatio}dppx)`)
    const handler = () => { off(); changed(); listen() }
    query.addEventListener('change', handler)
    off = () => query.removeEventListener('change', handler)
  }
  listen()
  return () => off()
}
