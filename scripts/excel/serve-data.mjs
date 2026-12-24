// A small web server on this computer for make-data.ps1 and manual checks: node scripts/excel/serve-data.mjs [port]
import { createServer } from 'node:http'

const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAgAAAAGCAIAAABxZ0isAAAAEklEQVR42mP4z8CAFTEMLQkAnpQv0dSqBM8AAAAASUVORK5CYII=', 'base64')
const pages = {
  '/text': ['text/plain; charset=utf-8', 'hello from the server'],
  '/pic.png': ['image/png', png],
  '/data.csv': ['text/csv; charset=utf-8', 'Region,Amount\r\nNorth,10.5\r\nSouth,20\r\n'],
  '/data.json': ['application/json', JSON.stringify([{ id: 1, name: 'Ann', tags: ['a', 'b'] }, { id: 2, name: 'Bob', tags: [] }])],
  '/table.html': ['text/html; charset=utf-8', '<!doctype html><title>T</title><h1>Prices</h1><table><tr><th>Item</th><th>Price</th></tr><tr><td>Apple</td><td>1.50</td></tr><tr><td>Pear &amp; Fig</td><td>2.25</td></tr></table><script>document.title="x"</script>']
}
const server = createServer((req, res) => {
  const hit = pages[(req.url ?? '').split('?')[0]]
  if (!hit) return void res.writeHead(404).end('not found')
  res.writeHead(200, { 'content-type': hit[0] }).end(hit[1])
})
server.listen(Number(process.argv[2] ?? 0), '127.0.0.1', () => console.log(`http://127.0.0.1:${server.address().port}`))
