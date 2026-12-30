// Docker build step: bundles the server and its packages into dist/, laid out like the repo. Loading only the
// code that is used roughly halves what the MCP SDK costs in memory. Usage: node scripts/bundle.mjs
import { cpSync, mkdirSync, readFileSync, rmSync } from 'node:fs'
import { build } from 'esbuild'

// The SDK loads Ajv only to check answers to elicitation, which no tool here asks for. It has no switch for
// this (modelcontextprotocol/typescript-sdk#3269); drop the plugin when it gets one.
const SHIMS = '@modelcontextprotocol/server/_shims'
let replaced = false
const withoutAjv = {
  name: 'without-ajv',
  setup(build) {
    build.onResolve({ filter: /^@modelcontextprotocol\/server\/_shims$/ }, () => ({ path: SHIMS, namespace: 'without-ajv' }))
    build.onLoad({ filter: /.*/, namespace: 'without-ajv' }, () => {
      replaced = true
      return {
        contents: `export { default as process } from 'node:process'
          export class DefaultJsonSchemaValidator { getValidator() { throw new Error('No JSON Schema validator is bundled: see scripts/bundle.mjs') } }`
      }
    })
  }
}

rmSync('dist', { recursive: true, force: true })
const { metafile } = await build({
  entryPoints: ['src/server.ts'],
  outdir: 'dist/src',
  bundle: true,
  splitting: true,
  platform: 'node',
  format: 'esm',
  target: 'node26',
  // Names stay readable in stack traces.
  minifyWhitespace: true,
  minifySyntax: true,
  metafile: true,
  // CommonJS packages inside an ES module still call require for Node's own modules.
  banner: { js: "import { createRequire } from 'node:module'; const require = createRequire(import.meta.url);" },
  plugins: [withoutAjv]
})
if (!replaced || Object.keys(metafile.inputs).some((path) => /ajv/i.test(path) && !path.startsWith('without-ajv:'))) {
  throw new Error('The MCP SDK loads Ajv another way now: fix withoutAjv in scripts/bundle.mjs')
}

// Read at run time next to the code: the geometry table, the MCP skills, and package versions (RENDER_VERSION).
cpSync('src', 'dist/src', { recursive: true, filter: (path) => !path.endsWith('.ts') })
for (const name of Object.keys(JSON.parse(readFileSync('package.json', 'utf8')).dependencies)) {
  mkdirSync(`dist/node_modules/${name}`, { recursive: true })
  cpSync(`node_modules/${name}/package.json`, `dist/node_modules/${name}/package.json`)
}
