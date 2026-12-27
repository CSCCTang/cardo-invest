/**
 * cardo-invest 面板服务（Host 半）。
 *
 * 设计依据：
 *  - tcsensen 的可复用做法：只监听 127.0.0.1、listen(0) 随机端口、令牌 TTL、closeAllConnections
 *  - DSH practices.md：管理界面应走 slot + 主题令牌；独立页只用于 3D 等必须全屏的场景
 *
 * 本文件只做三件事：
 *  1. 起一个只监听回环的 HTTP 服务
 *  2. 签发/校验一次性令牌（15 分钟）
 *  3. 把「开工.py」包成 SSE 流：面板点按钮 → 后端 spawn → 逐行推回前端
 *
 * 不改流水线一行代码：--workspace / --project / --from / --to / --check 原样透传。
 */
import { randomBytes } from 'node:crypto'
import { createServer } from 'node:http'
import { spawn } from 'node:child_process'
import { existsSync, readFileSync, statSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const PANEL_DIR = dirname(fileURLToPath(import.meta.url))
const TOKEN_TTL_MS = 15 * 60_000
// Fetch/浏览器会拒绝部分知名端口，listen(0) 偶尔会分到，重试
const BLOCKED_PORTS = new Set([1, 7, 9, 11, 13, 15, 17, 19, 20, 21, 22, 23, 25, 37, 42, 43, 53, 69, 77, 79, 87, 95, 101, 102, 103, 104, 109, 110, 111, 113, 115, 117, 119, 123, 135, 137, 139, 143, 161, 179, 389, 427, 465, 512, 513, 514, 515, 526, 530, 531, 532, 540, 548, 554, 556, 563, 587, 601, 636, 989, 990, 993, 995, 1719, 1720, 1723, 2049, 3659, 4045, 5060, 5061, 6000, 6566, 6665, 6666, 6667, 6668, 6669, 6697, 10080])


/**
 * 读工作区的运行日志，返回「上次跑到哪」。
 * 2026-12-27 P2-2：开工.py 本来就写 过程文件/00-总控/运行日志.json，
 * 面板只是没读 —— 关掉页面再打开就一片空白，用户最想知道「续跑填几」。
 */
function readLastRun(ws) {
  const candidates = [
    join(ws, '过程文件', '00-总控', '运行日志.json'),
    join(ws, '过程文件', '00-总控', '引擎项目', '05_过程', '投资决策', '运行日志.json'),
  ]
  for (const p of candidates) {
    if (!existsSync(p)) continue
    try {
      const d = JSON.parse(readFileSync(p, 'utf8'))
      // 2026-12-27 对抗测试修复：两种结构都认
      //   invest/ahp → { steps: [{step,...}], failedStep, finishedAt }
      //   status/osgb → { entries: [{step,name,status,exit,at}] }
      const list = Array.isArray(d.steps) ? d.steps
        : Array.isArray(d.entries) ? d.entries : []
      if (list.length === 0) return null

      const pickStep = (row) => String(row?.step ?? row?.name ?? row?.id ?? '')

      // 失败步：优先看显式字段，否则扫 status/exit
      let failedStep = typeof d.failedStep === 'string' && d.failedStep ? d.failedStep : null
      if (!failedStep) {
        const bad = list.find((r) => {
          const s = String(r?.status ?? '').toUpperCase()
          const e = Number(r?.exit ?? 0)
          return s === 'FAIL' || s === 'ERROR' || (Number.isFinite(e) && e !== 0)
        })
        if (bad) failedStep = pickStep(bad)
      }

      const last = list[list.length - 1]
      return {
        finishedAt: d.finishedAt ?? last?.at ?? last?.finishedAt ?? null,
        startedAt: d.startedAt ?? list[0]?.at ?? null,
        projectName: d.projectName ?? null,
        scenario: d.scenario ?? null,
        totalSteps: list.length,
        lastStep: pickStep(last) || null,
        failedStep,
        // 续跑建议：失败就从失败那步起；全过就为空
        resumeFrom: failedStep ?? null,
      }
    } catch {
      return null
    }
  }
  return null
}

/** 包根 → 技能目录（spawn 用）。
 *  server.js 在 <包根>/panel/ 里，skills/ 在上一级。 */
function skillRoot() {
  return join(dirname(dirname(fileURLToPath(import.meta.url))), 'skills')
}


/** 不许当工作区的目录（对抗测试新增）：防止误把系统目录跑坏 */
const FORBIDDEN_ROOTS = [
  'c:\\', 'c:\\windows', 'c:\\program files', 'c:\\program files (x86)',
  'c:\\programdata', 'c:\\users', 'c:\\users\\public',
]

/** 本包 开工.py 的专属参数（前端填了才传） */
const EXTRA_KEYS = ['research', 'intake']

export class PanelServer {
  constructor(options = {}) {
    this.pkgName = options.pkgName || 'cardo-invest'
    this.label = options.label || this.pkgName
    this.server = undefined
    this.port = 0
    this.tokens = new Map()   // token → 过期时间戳
    this.children = new Set()
    this.running = new Map()   // 工作区路径 → 开始时间，防并发 // 正在跑的 开工.py 进程
    this.stopped = false
  }

  async start() {
    for (let attempt = 0; attempt < 10; attempt += 1) {
      const server = createServer((req, res) => { void this.handle(req, res) })
      // 2026-12-27 P2-4：URL 超过 Node 的 maxHeaderSize 时，请求进不了 handler，
      // 默认表现是 ECONNRESET（用户只看到「连接中断」）。这里回一句人话。
      server.on('clientError', (error, socket) => {
        if (socket.writable) {
          const tooLong = String(error?.code ?? '').includes('HPE_HEADER_OVERFLOW')
          const msg = tooLong
            ? '请求地址太长（多半是项目名或路径过长）。请缩短后重试。'
            : '请求格式有误，已被拒绝。'
          socket.end(
            'HTTP/1.1 431 Request Header Fields Too Large\r\n' +
            'content-type: text/plain; charset=utf-8\r\n' +
            `content-length: ${Buffer.byteLength(msg)}\r\n` +
            'connection: close\r\n\r\n' + msg,
          )
        } else {
          socket.destroy()
        }
      })
      await new Promise((ok, bad) => {
        const onError = (e) => { server.off('listening', onListening); bad(e) }
        const onListening = () => { server.off('error', onError); ok() }
        server.once('error', onError)
        server.once('listening', onListening)
        // 只绑回环：外部机器连不上
        server.listen(0, '127.0.0.1')
      })
      const address = server.address()
      if (address === null || typeof address === 'string') {
        await new Promise((r) => server.close(r))
        throw new Error(`${this.label} 面板没有监听地址`)
      }
      if (BLOCKED_PORTS.has(address.port)) {
        await new Promise((r) => server.close(r))
        continue
      }
      this.server = server
      this.port = address.port
      return this
    }
    throw new Error(`${this.label} 面板找不到可用的回环端口`)
  }

  origin() { return `http://127.0.0.1:${this.port}` }

  /** 签发令牌，返回带 #令牌 的完整链接（# 片段不会进 Referer，也不会进服务端日志） */
  issue() {
    const token = randomBytes(24).toString('base64url')
    this.tokens.set(token, Date.now() + TOKEN_TTL_MS)
    // 顺手清过期令牌，防止 Map 无限增长
    const now = Date.now()
    for (const [k, exp] of this.tokens) if (exp <= now) this.tokens.delete(k)
    return `${this.origin()}/panel#${token}`
  }

  valid(token) {
    const exp = this.tokens.get(token)
    if (exp === undefined) return false
    if (exp <= Date.now()) { this.tokens.delete(token); return false }
    return true
  }

  async stop() {
    this.stopped = true
    for (const child of this.children) { try { child.kill() } catch { /* 已退出 */ } }
    this.children.clear()
    this.tokens.clear()
    if (this.server === undefined) return
    const server = this.server
    this.server = undefined
    await new Promise((r) => { server.close(() => r()); server.closeAllConnections?.() })
  }

  // ---------------------------------------------------------------- HTTP

  async handle(req, res) {
    const url = new URL(req.url ?? '/', this.origin())
    try {
      if (url.pathname === '/panel') return this.serveFile(res, 'panel.html', 'text/html; charset=utf-8')
      if (url.pathname === '/panel.css') return this.serveFile(res, 'panel.css', 'text/css; charset=utf-8')
      if (url.pathname === '/panel.js') return this.serveFile(res, 'panel.js', 'text/javascript; charset=utf-8')

      if (url.pathname === '/api/status') {
        const token = url.searchParams.get('t') ?? ''
        if (!this.valid(token)) return this.json(res, 401, { ok: false, error: '令牌无效或已过期' })
        // 2026-12-27 P2-2：顺手读一下工作区运行日志，告诉用户「上次跑到哪了」
        const wsParam = (url.searchParams.get('workspace') ?? '').trim()
        return this.json(res, 200, {
          ok: true,
          pkg: this.pkgName,
          label: this.label,
          skillRoot: skillRoot(),
          // 2026-12-27 V-1：不再把 process.cwd() 当工作区默认值。
          // cwd 是插件源码目录，直接点运行会把 packages/ 改造成工作区。
          cwd: null,
          lastRun: wsParam ? readLastRun(resolve(wsParam)) : null,
        })
      }

      if (url.pathname === '/api/run') {
        const token = url.searchParams.get('t') ?? ''
        if (!this.valid(token)) return this.json(res, 401, { ok: false, error: '令牌无效或已过期' })
        return this.runPipeline(req, res, url)
      }

      return this.json(res, 404, { ok: false, error: '没有这个路径' })
    } catch (error) {
      return this.json(res, 500, { ok: false, error: String(error?.message ?? error) })
    }
  }

  serveFile(res, name, type) {
    const path = join(PANEL_DIR, name)
    if (!existsSync(path)) return this.json(res, 404, { ok: false, error: `缺面板文件 ${name}` })
    const body = readFileSync(path)
    res.writeHead(200, {
      'content-type': type,
      'cache-control': 'no-store',
      // 面板只加载自己的脚本，禁止一切外部引用
      'content-security-policy': "default-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; connect-src 'self'; object-src 'none'; frame-ancestors 'none'; base-uri 'none'; form-action 'none'",
      'referrer-policy': 'no-referrer',
    })
    res.end(body)
  }

  json(res, code, payload) {
    res.writeHead(code, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' })
    res.end(JSON.stringify(payload))
  }

  /**
   * 跑流水线，用 SSE 把每一行推回前端。
   * 参数原样透传给 开工.py —— 前端不拼 shell 字符串，杜绝注入。
   */
  runPipeline(req, res, url) {
    const workspace = (url.searchParams.get('workspace') ?? '').trim()
    const project = (url.searchParams.get('project') ?? '').trim()
    const from = (url.searchParams.get('from') ?? '').trim()
    const to = (url.searchParams.get('to') ?? '').trim()
    const check = url.searchParams.get('check') === '1'

    if (!workspace) return this.json(res, 400, { ok: false, error: '请先选择工作区' })
    const ws = resolve(workspace)

    // 2026-12-27 对抗测试修复：原来只查 existsSync，传系统目录或文件也能过。
    // 工作区必须是真实存在的「目录」，且不能是磁盘根或系统目录。
    if (!existsSync(ws)) return this.json(res, 400, { ok: false, error: `工作区不存在：${ws}` })
    if (!statSync(ws).isDirectory()) {
      return this.json(res, 400, { ok: false, error: `工作区必须是目录，不是文件：${ws}` })
    }
    // 前缀匹配：C:\Windows\System32 这类子目录也要拦住（对抗测试抓到的漏网）
    if (FORBIDDEN_ROOTS.some((root) => {
      const w = ws.toLowerCase(), r = root.toLowerCase()
      return w === r || w.startsWith(r.endsWith('\\') ? r : r + '\\')
    })) {
      return this.json(res, 400, { ok: false, error: `不能把系统目录当工作区：${ws}` })
    }
    if (ws.length > 240) {
      return this.json(res, 400, { ok: false, error: '工作区路径过长（超过 240 字符）' })
    }

    // 表单字段限长，防止有人塞超长串把命令行撑爆
    for (const [key, val] of [['project', project], ['from', from], ['to', to]]) {
      if (val.length > 200) return this.json(res, 400, { ok: false, error: `${key} 过长（超过 200 字符）` })
    }
    if (from && !/^\d{1,2}$/.test(from)) {
      return this.json(res, 400, { ok: false, error: '从第几步开始只接受两位以内数字，如 05' })
    }
    if (to && !/^\d{1,2}$/.test(to)) {
      return this.json(res, 400, { ok: false, error: '跑到第几步为止只接受两位以内数字，如 08' })
    }

    const script = join(skillRoot(), this.pkgName, '开工.py')
    if (!existsSync(script)) return this.json(res, 500, { ok: false, error: `找不到 ${script}` })

    // 2026-12-27 对抗评审修复：同一工作区不许并发跑，否则两个进程同时写 过程文件/
    const wsKey = ws.toLowerCase()
    if (this.running.has(wsKey)) {
      return this.json(res, 409, {
        ok: false,
        error: `这个工作区正在跑（开始于 ${this.running.get(wsKey)}），请等它结束或刷新页面看结果`,
      })
    }
    this.running.set(wsKey, new Date().toLocaleTimeString('zh-CN'))

    const args = [script, '--workspace', ws, '--no-install']
    if (project) args.push('--project', project)
    if (from) args.push('--from', from)
    if (to) args.push('--to', to)
    if (check) args.push('--check')

    // 包专属参数：前端表单填了什么就传什么，没填不传（保持 开工.py 默认行为）
    for (const key of EXTRA_KEYS) {
      const value = (url.searchParams.get(key) ?? '').trim()
      if (value === '') continue
      if (value === '1') { args.push('--' + key) } else { args.push('--' + key, value) }
    }

    res.writeHead(200, {
      'content-type': 'text/event-stream; charset=utf-8',
      'cache-control': 'no-store',
      connection: 'keep-alive',
      'x-accel-buffering': 'no',
    })
    const send = (event, data) => {
      if (res.writableEnded) return
      res.write(`event: ${event}\ndata: ${JSON.stringify(data)}\n\n`)
    }

    send('start', { args: args.slice(1) })
    const child = spawn('python', args, {
      cwd: ws,
      env: { ...process.env, PYTHONIOENCODING: 'utf-8', PYTHONUNBUFFERED: '1' },
      windowsHide: true,
    })
    this.children.add(child)

    // 没装 Python 时 spawn 抛 ENOENT，给一句人话
    child.on('error', (error) => {
      const hint = error?.code === 'ENOENT'
        ? '本机找不到 python 命令。请先装 Python 3.11+，或用便携包的 runtime\\python。'
        : `启动失败：${error?.message ?? error}`
      send('err', { line: hint })
    })

    const pump = (stream, channel) => {
      let buffer = ''
      stream.setEncoding('utf8')
      stream.on('data', (chunk) => {
        buffer += chunk
        const lines = buffer.split(/\r?\n/)
        buffer = lines.pop() ?? ''
        for (const line of lines) if (line.trim()) send(channel, { line })
      })
      stream.on('end', () => { if (buffer.trim()) send(channel, { line: buffer }) })
    }
    pump(child.stdout, 'out')
    pump(child.stderr, 'err')

    // SSE 心跳：15 秒一条注释，防止中间层把长时间没数据的连接掐掉
    const heartbeat = setInterval(() => { if (!res.writableEnded) res.write(': ping\n\n') }, 15_000)
    child.on('close', () => clearInterval(heartbeat))
    req.on('close', () => clearInterval(heartbeat))

    child.on('close', (code) => {
      this.children.delete(child)
      this.running.delete(wsKey)
      send('done', { code })
      if (!res.writableEnded) res.end()
    })

    // 用户关页面 → 杀进程，不留后台僵尸
    req.on('close', () => {
      if (!child.killed && child.exitCode === null) { try { child.kill() } catch { /* 已退出 */ } }
    })
  }
}
