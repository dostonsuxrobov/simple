'use strict'

const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const test = require('node:test')
const ts = require('typescript')

/** The module with a clock the test moves by hand. */
function load() {
  const source = fs.readFileSync(path.resolve(__dirname, '..', 'src', 'lib', 'scrollPace.ts'), 'utf8')
  const clock = { now: 1000, timers: new Map(), next: 1 }
  const exports = {}
  new Function('exports', 'performance', 'setTimeout', 'clearTimeout', ts.transpileModule(source, { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText)(
    exports,
    { now: () => clock.now },
    (run, delay) => { clock.timers.set(clock.next, { run, at: clock.now + delay }); return clock.next++ },
    (id) => clock.timers.delete(id),
  )
  exports.advance = async (ms) => {
    clock.now += ms
    for (const [id, timer] of [...clock.timers]) if (timer.at <= clock.now) { clock.timers.delete(id); timer.run() }
    await new Promise((resolve) => setImmediate(resolve))
  }
  return exports
}

test('the text of pages flying past waits until scrolling slows down', async () => {
  const pace = load()
  let ready = false
  const ask = () => { ready = false; void pace.scrollingSlow().then(() => { ready = true }) }
  ask()
  await pace.advance(0)
  assert.ok(ready, 'at rest nothing waits')

  let top = 0
  const scroll = async (step, times) => { for (let count = 0; count < times; count += 1) { pace.noteScroll(top += step); await pace.advance(40) } }
  await scroll(120, 10)
  ask()
  await pace.advance(0)
  assert.ok(ready, 'reading speed never waits')

  await scroll(700, 8)
  ask()
  await scroll(700, 8)
  assert.equal(ready, false)
  await pace.advance(200)
  assert.ok(ready, 'the stop is noticed without another scroll event')

  await scroll(700, 8)
  ask()
  await scroll(60, 10)
  assert.ok(ready, 'slowing down is enough')
})

test('a single jump to another page is not fast scrolling', async () => {
  const pace = load()
  pace.noteScroll(0)
  await pace.advance(20)
  pace.noteScroll(90000)
  assert.equal(pace.isScrollingFast(), false)
})
