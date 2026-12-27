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
import { randomBytes, timingSafeEqual } from 'node:crypto'
import { createServer } from 'node:http'
import { spawn } from 'node:child_process'
import { existsSync, readFileSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const PANEL_DIR = dirname(fileURLToPath(import.meta.url))
const TOKEN_TTL_MS = 15 * 60_000
// Fetch/浏览器会拒绝部分知名端口，listen(0) 偶尔会分到，重试
const BLOCKED_PORTS = new Set([1, 7, 9, 11, 13, 15, 17, 19, 20, 21, 22, 23, 25, 37, 42, 43, 53, 69, 77, 79, 87, 95, 101, 102, 103, 104, 109, 110, 111, 113, 115, 117, 119, 123, 135, 137, 139, 143, 161, 179, 389, 427, 465, 512, 513, 514, 515, 526, 530, 531, 532, 540, 548, 554, 556, 563, 587, 601, 636, 989, 990, 993, 995, 1719, 1720, 1723, 2049, 3659, 4045, 5060, 5061, 6000, 6566, 6665, 6666, 6667, 6668, 6669, 6697, 10080])

/** 包根 → 技能目录（spawn 用）。
 *  server.js 在 <包根>/panel/ 里，skills/ 在上一级。 */
function skillRoot() {
  return join(dirname(dirname(fileURLToPath(import.meta.url))), 'skills')
}

/** 本包 开工.py 的专属参数（前端填了才传） */
const EXTRA_KEYS = ['research', 'intake']

export class PanelServer {
  constructor(options = {}) {
    this.pkgName = options.pkgName || 'cardo-invest'
    this.label = options.label || this.pkgName
    this.server = undefined
    this.port = 0
    this.tokens = new Map()   // token → 过期时间戳
    this.children = new Set() // 正在跑的 开工.py 进程
    this.stopped = false
  }

  async start() {
    for (let attempt = 0; attempt < 10; attempt += 1) {
      const server = createServer((req, res) => { void this.handle(req, res) })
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
        return this.json(res, 200, {
          ok: true,
          pkg: this.pkgName,
          label: this.label,
          skillRoot: skillRoot(),
          cwd: process.cwd(),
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
      'content-security-policy': "default-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; connect-src 'self'",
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
    if (!existsSync(ws)) return this.json(res, 400, { ok: false, error: `工作区不存在：${ws}` })

    const script = join(skillRoot(), this.pkgName, '开工.py')
    if (!existsSync(script)) return this.json(res, 500, { ok: false, error: `找不到 ${script}` })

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

    child.on('error', (error) => {
      send('err', { line: `启动失败：${error.message}（本机是否装了 Python？）` })
    })
    child.on('close', (code) => {
      this.children.delete(child)
      send('done', { code })
      if (!res.writableEnded) res.end()
    })

    // 用户关页面 → 杀进程，不留后台僵尸
    req.on('close', () => {
      if (!child.killed && child.exitCode === null) { try { child.kill() } catch { /* 已退出 */ } }
    })
  }
}
