/**
 * 「接下来怎么做」验证：三种退出码各真跑一次，检查返回值是否给出对应指引。
 *
 * 股东：「/cardo-invest → 跑流水线，**并告诉用户接下来怎么做**」
 *
 * 用法：node nexttest.mjs <包名> <包目录> <成功工作区> <缺料工作区>
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'

const pkgName = process.argv[2]
const pkgDir = process.argv[3]
const okWs = process.argv[4]
const emptyWs = process.argv[5]
let failed = 0
const check = (n, ok, d = '') => {
  console.log(`  ${ok ? 'OK ' : 'BAD'} ${n}${d ? ' — ' + d : ''}`)
  if (!ok) failed += 1
}

const src = readFileSync(join(pkgDir, 'index.js'), 'utf8')
const mainIdx = src.indexOf(`name: '${pkgName}',`)
const panelIdx = src.indexOf(`name: '${pkgName}-panel'`)
const mainBlock = src.slice(mainIdx, panelIdx)

// ---- 静态：三支都得有 ----
check('有成功分支（code === 0）', mainBlock.includes('out.code === 0'))
check('有缺料分支（code === 3）', mainBlock.includes('out.code === 3'))
check('有失败分支（else）', mainBlock.includes('} else {'))
check('成功分支有「接下来」', mainBlock.includes("'## 接下来'"))
check('成功分支提成果目录', mainBlock.includes('成果文件'))
check('成功分支有自审提示', mainBlock.includes('自审'))
check('缺料分支提「输入文件」', mainBlock.includes('输入文件'))
check('缺料分支说「不是故障」', mainBlock.includes('不是故障'))
check('缺料分支说「续跑」', mainBlock.includes('续跑'))
check('失败分支提「失败原因」', mainBlock.includes('失败原因'))
check('失败分支提运行日志', mainBlock.includes('运行日志'))

// ---- 动态：抠 handler 真跑 ----
// 用大括号配平抠 handler 体（正则会被内部嵌套的 } 打断）
const hs = mainBlock.indexOf('handler: async')
let body = ''
if (hs >= 0) {
  const braceStart = mainBlock.indexOf('{', hs)
  let depth = 0, i = braceStart
  for (; i < mainBlock.length; i++) {
    if (mainBlock[i] === '{') depth++
    else if (mainBlock[i] === '}') { depth--; if (depth === 0) break }
  }
  body = mainBlock.slice(braceStart + 1, i)
}
if (!body.trim()) {
  console.log('  BAD 提取 handler 失败')
  process.exit(1)
}
body = body
  .replace(/await import\('node:fs'\)/g, 'fsMod')
  .replace(/await import\('node:child_process'\)/g, 'cpMod')
  .replace(/await import\('node:path'\)/g, 'pathMod')
const fsMod = await import('node:fs')
const cpMod = await import('node:child_process')
const pathMod = await import('node:path')
const skillDir = join(pkgDir, 'skills', pkgName)
// eslint-disable-next-line no-new-func
const handler = new Function('fsMod', 'cpMod', 'pathMod', 'skillDir',
  `return (async (invocation) => {${body}})`)(fsMod, cpMod, pathMod, skillDir)

function show(label, text) {
  console.log(`\n  ── ${label} ──`)
  for (const ln of String(text ?? '').split('\n').slice(0, 22)) console.log('    ' + ln.slice(0, 100))
}

// 场景 A：缺料工作区（空目录）→ 应该是 code 3，给补料指引
if (emptyWs) {
  console.log('  … 缺料场景真跑')
  const r = await handler({ rawInput: emptyWs })
  const t = String(r.text ?? '')
  check('缺料场景给出「## 接下来」', t.includes('## 接下来'))
  check('缺料场景提到补料', t.includes('输入文件') || t.includes('补齐材料'))
  check('缺料场景给续跑办法', t.includes('续跑') || t.includes(`/${pkgName} `))
  show('缺料场景返回', t)
}

// 场景 B：有料工作区 → 可能是 0 也可能中间挂，但必须给「接下来」
if (okWs) {
  console.log('\n  … 有料场景真跑（可能几十秒）')
  const r = await handler({ rawInput: okWs })
  const t = String(r.text ?? '')
  check('有料场景给出「## 接下来」', t.includes('## 接下来'))
  check('有料场景三种指引之一', /看成果|补齐材料|失败原因/.test(t))
  show('有料场景返回', t)
}

console.log(failed === 0 ? '\n  结果: PASS' : `\n  结果: FAIL（${failed} 项）`)
process.exit(failed === 0 ? 0 : 1)
