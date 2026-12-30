// Docker build step: turns src/*.ts into .js in place, with the same type stripping `node src/server.ts` does.
import { readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { stripTypeScriptTypes } from 'node:module'
for (const name of readdirSync('src').filter((name) => name.endsWith('.ts'))) {
  const code = stripTypeScriptTypes(readFileSync(`src/${name}`, 'utf8')).replace(/((?:from|import) ?\(?')(\.[^']+)\.ts'/g, "$1$2.js'")
  if (/'\.[^']*\.ts'/.test(code)) throw new Error(`${name} still imports a .ts file`)
  writeFileSync(`src/${name.slice(0, -3)}.js`, code)
  rmSync(`src/${name}`)
}
