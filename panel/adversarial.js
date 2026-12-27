/**
 * 对抗测试：主动攻击面板，验证防护是否真的生效。
 * 不是「跑一遍看没崩」，是「拿坏输入打它」。
 *
 * 用法：node adversarial.js <包名>
 */
import { PanelServer } from './server.js'

const pkgName = process.argv[2] || 'cardo-invest'
const panel = new PanelServer({ pkgName, label: pkgName })
let failed = 0
const check = (n, ok, d = '') => {
  console.log(`  ${ok ? 'OK ' : 'BAD'} ${n}${d ? ' — ' + d : ''}`)
  if (!ok) failed += 1
}

async function probe(qs) {
  const res = await fetch(panel.origin() + '/api/run?' + qs)
  const ct = res.headers.get('content-type') || ''
  // 若是 SSE（200），读完立刻断开
  if (ct.includes('event-stream')) {
    try { await res.body?.cancel() } catch { /* 忽略 */ }
    return { status: res.status, sse: true }
  }
  const body = await res.text()
  return { status: res.status, sse: false, body }
}

try {
  await panel.start()
  const token = panel.issue().split('#')[1]
  const base = `t=${encodeURIComponent(token)}`

  console.log('  --- 攻击 1：系统目录 ---')
  for (const bad of ['C:\\', 'C:\\Windows', 'C:\\Windows\\System32', 'C:\\Program Files']) {
    const r = await probe(`${base}&workspace=${encodeURIComponent(bad)}`)
    check(`拒绝 ${bad}`, r.status === 400 && !r.sse, `HTTP ${r.status}`)
  }

  console.log('  --- 攻击 2：传文件而非目录 ---')
  const r2 = await probe(`${base}&workspace=${encodeURIComponent('C:\\Windows\\System32\\drivers\\etc\\hosts')}`)
  check('拒绝文件当工作区', r2.status === 400, `HTTP ${r2.status} ${r2.body?.slice(0, 60) ?? ''}`)

  console.log('  --- 攻击 3：超长路径 ---')
  const long = 'C:\\' + 'a'.repeat(300)
  const r3 = await probe(`${base}&workspace=${encodeURIComponent(long)}`)
  check('拒绝超长路径', r3.status === 400, `HTTP ${r3.status}`)

  console.log('  --- 攻击 4：步数参数注入 ---')
  const ws = 'D:\\TCEnterprise\\CSCCCardo\\work\\2026-12-27 四包实跑\\invest'
  for (const bad of ['05;rm -rf /', '$(whoami)', '../../etc', '1'.repeat(50)]) {
    const r = await probe(`${base}&workspace=${encodeURIComponent(ws)}&from=${encodeURIComponent(bad)}`)
    check(`拒绝 from=${bad.slice(0, 20)}`, r.status === 400, `HTTP ${r.status}`)
  }

  console.log('  --- 攻击 5：超长 project ---')
  const r5 = await probe(`${base}&workspace=${encodeURIComponent(ws)}&project=${encodeURIComponent('x'.repeat(300))}`)
  check('拒绝超长项目名', r5.status === 400, `HTTP ${r5.status}`)

  console.log('  --- 攻击 6：令牌 ---')
  const r6 = await probe(`t=deadbeef&workspace=${encodeURIComponent(ws)}`)
  check('拒绝假令牌', r6.status === 401, `HTTP ${r6.status}`)

  console.log('  --- 攻击 7：路径穿越拿静态文件 ---')
  for (const bad of ['/panel/../server.js', '/../index.js', '/panel/../../package.json']) {
    const res = await fetch(panel.origin() + bad)
    const leaked = (await res.text()).includes('PanelServer')
    check(`不泄露源码 ${bad}`, !leaked, `HTTP ${res.status}`)
  }

  console.log('  --- 攻击 8：正常请求仍然放行（别把自己锁死）---')
  const ok = await probe(`${base}&workspace=${encodeURIComponent(ws)}&check=1&from=01`)
  check('合法请求放行', ok.status === 200, `HTTP ${ok.status}`)

  await panel.stop()
} catch (error) {
  console.log('  BAD 异常 — ' + (error?.message ?? error))
  failed += 1
  await panel.stop().catch(() => {})
}

console.log(failed === 0 ? '\n  结果: PASS' : `\n  结果: FAIL（${failed} 项）`)
process.exit(failed === 0 ? 0 : 1)
