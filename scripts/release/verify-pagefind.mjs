import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'
import { readFile } from 'node:fs/promises'
import { resolve } from 'node:path'
import { pathToFileURL } from 'node:url'

const [mode, directory, version, ...extraPairs] = process.argv.slice(2)
assert.ok(mode === 'local' || mode === 'online', 'Usage: verify-pagefind.mjs <local|online> <dir> <version> [term=path ...]')
assert.ok(version, 'Release version is required')

const slug = version.replace(/\./g, '')
const root = resolve(directory)
const origin = process.env.OFDRW_DOCS_ORIGIN || 'https://whynpc9.github.io'
const base = process.env.OFDRW_DOCS_BASE || '/ofdrw.net/'
const script = mode === 'online' ? 'pagefind.js' : 'pagefind/pagefind.js'

const nativeFetch = globalThis.fetch
const fetched = new Map()
globalThis.fetch = async (input, options) => {
  const value = typeof input === 'string' ? input : input.url ?? input.href
  const url = new URL(value, origin)
  if (url.origin !== origin || !url.pathname.startsWith(base + 'pagefind/')) {
    return nativeFetch(input, options)
  }
  let body
  if (mode === 'local') {
    body = await readFile(resolve(root, url.pathname.slice(base.length)))
  } else {
    if (!fetched.has(url.href)) {
      const args = [
        '-4', '--http1.1', '--tls-max', '1.2', '-fsS', '--compressed',
        '--connect-timeout', '5', '--max-time', '12', '--retry', '3', '--retry-all-errors',
        url.href,
      ]
      fetched.set(url.href, execFileSync('curl', args))
    }
    body = fetched.get(url.href)
  }
  return new Response(body, {
    headers: { 'Content-Type': url.pathname.endsWith('.wasm') ? 'application/wasm' : 'application/octet-stream' },
  })
}

const checks = [[version, `/releases/${slug}/`]]
for (const pair of extraPairs) {
  const idx = pair.indexOf('=')
  assert.ok(idx > 0, `Expected term=expectedSuffix, got: ${pair}`)
  checks.push([pair.slice(0, idx), pair.slice(idx + 1)])
}

const pagefind = await import(pathToFileURL(resolve(root, script)))
await pagefind.options({ basePath: origin + base + 'pagefind/', baseUrl: base })
for (const [term, expected] of checks) {
  const response = await pagefind.search(term)
  let found = false
  for (const result of response.results) {
    const entry = await result.data()
    if (entry.url.endsWith(expected)) {
      found = true
      break
    }
  }
  assert.ok(found, `${term} did not find ${expected}`)
  console.log(mode, term, expected)
}
