/**
 * Cardo 面板逻辑。
 * 令牌放在 location.hash（不会进 Referer，也不会被服务端记进访问日志），
 * 页面加载后立刻从地址栏抹掉，防止被截图或复制地址时带走。
 */
(function () {
  'use strict'

  const $ = (id) => document.getElementById(id)
  const elWs = $('ws'), elProj = $('proj'), elFrom = $('from'), elTo = $('to')
  const elChk = $('chk'), elRun = $('run'), elMsg = $('msg')
  const elLog = $('log'), elSteps = $('steps'), elStamp = $('stamp'), elClear = $('clear')

  // ---- 取令牌
  const raw = location.hash.slice(1)
  const token = decodeURIComponent(raw)
  if (token) {
    history.replaceState(null, '', location.pathname + location.search)
  }
  if (!token) {
    say('链接里没有令牌。请回到 DSH 对话，重新输入命令获取新链接。', true)
    elRun.disabled = true
    return
  }

  // 记住上次填的工作区，省得每次重填
  try {
    elWs.value = localStorage.getItem('cardo.ws') || ''
    elProj.value = localStorage.getItem('cardo.project') || ''
  } catch (e) { /* 隐私模式下 localStorage 可能不可用，忽略 */ }

  // ---- 服务端状态自检
  fetch(`/api/status?t=${encodeURIComponent(token)}`)
    .then((r) => r.json())
    .then((d) => {
      if (!d.ok) { say(d.error || '面板服务不可用', true); elRun.disabled = true; return }
      say(`就绪 · ${d.label}`)
      if (!elWs.value && d.cwd) elWs.value = d.cwd
    })
    .catch(() => { say('连不上本机面板服务，请回 DSH 重新打开', true); elRun.disabled = true })

  function say(text, bad) {
    elMsg.textContent = text
    elMsg.className = bad ? 'msg bad' : 'msg'
  }

  // ---- 进度行
  // 2026-12-27 对抗评审修复：开工.py 真实输出是 [0/4] [1/4] … [4/4]，
  // 以及 [完成] [失败] [待确认] [STOP] [01]。原来的 /^\[(0\d|1\d)\]/ 一条都匹配不上。
  const STEP_RE = /^\[\s*(?:([0-4])\/4|([0-9]{1,2})|(完成|失败|待确认|STOP|环境))\s*\]\s*(.+)$/
  const seen = new Map()

  function markStep(no, name, state) {
    let li = seen.get(no)
    if (!li) {
      li = document.createElement('li')
      li.innerHTML = '<span class="no"></span><span class="name"></span><span class="mark"></span>'
      li.querySelector('.no').textContent = no
      li.querySelector('.name').textContent = name
      elSteps.appendChild(li)
      seen.set(no, li)
    }
    const mark = li.querySelector('.mark')
    mark.className = 'mark ' + state
    mark.textContent = { ok: '通过', bad: '失败', warn: '有警告', run: '进行中' }[state] || ''
  }

  function feed(line, isErr) {
    const row = document.createElement('div')
    if (isErr) row.className = 'e'
    row.textContent = line
    elLog.appendChild(row)
    // 2026-12-27 对抗评审修复：日志行无上限会把浏览器拖死，超过 5000 行丢最早的
    while (elLog.childElementCount > 5000) elLog.removeChild(elLog.firstChild)
    elLog.scrollTop = elLog.scrollHeight

    const m = STEP_RE.exec(line.trim())
    if (m) markStep(m[1], m[2].trim(), 'run')

    if (/通过|PASS|ok=true|全部通过/i.test(line)) {
      if (m) markStep(m[1], m[2].trim(), 'ok')
    }
    if (/失败|FAIL|错误|Error|Traceback/i.test(line)) {
      if (m) markStep(m[1], m[2].trim(), 'bad')
    }
    if (/警告|warn/i.test(line)) {
      if (m) markStep(m[1], m[2].trim(), 'warn')
    }
  }

  elClear.addEventListener('click', () => { elLog.textContent = '' })

  // ---- 运行
  elRun.addEventListener('click', () => {
    const ws = elWs.value.trim()
    if (!ws) { say('请先填写工作区目录', true); elWs.focus(); return }

    try {
      localStorage.setItem('cardo.ws', ws)
      localStorage.setItem('cardo.project', elProj.value.trim())
    } catch (e) { /* 忽略 */ }

    elLog.textContent = ''
    elSteps.textContent = ''
    seen.clear()
    elRun.disabled = true
    say('正在运行…（第一次跑会久一点，可以切走，别关这个页面）')
    elStamp.textContent = new Date().toLocaleTimeString('zh-CN')

    const q = new URLSearchParams({
      t: token,
      workspace: ws,
      project: elProj.value.trim(),
      from: elFrom.value.trim(),
      to: elTo.value.trim(),
      check: elChk.checked ? '1' : '0',
    })


    // 包专属参数：填了才带，留空不传
    const extraBox = document.getElementById('extra')
    if (extraBox) {
      for (const input of extraBox.querySelectorAll('input')) {
        if (input.type === 'checkbox') {
          if (input.checked) q.set(input.id, '1')
        } else {
          const v = input.value.trim()
          if (v) q.set(input.id, v)
        }
      }
    }

    const es = new EventSource(`/api/run?${q}`)
    es.addEventListener('out', (e) => feed(JSON.parse(e.data).line, false))
    es.addEventListener('err', (e) => feed(JSON.parse(e.data).line, true))
    es.addEventListener('start', (e) => {
      feed('$ 开工.py ' + JSON.parse(e.data).args.join(' '), false)
    })
    es.addEventListener('done', (e) => {
      const code = JSON.parse(e.data).code
      es.close()
      elRun.disabled = false
      // 2026-12-27 对抗评审修复：退出码有语义，不能一律说「跑失败了」
      const CODE_TEXT = {
        0: '全部通过。成果在「工作区\\成果文件\\」里。',
        1: '流水线某一步失败了。上面日志里红色那行就是原因。',
        2: '环境或技能包有问题。多半是依赖没装齐，看上面日志。',
        3: '缺料，需要先补材料。这不是跑失败 —— 把材料放进「输入文件\\」后重跑即可。',
        '-4058': '本机找不到 Python。请装 Python 3.11+，或用便携包自带的 runtime\\python。',
      }
      const text = CODE_TEXT[code]
      if (text) {
        say(text, code !== 0 && code !== 3)
      } else {
        say(`程序以退出码 ${code} 结束。上面日志里红色那行是线索。`, true)
      }
    })
    es.onerror = () => {
      es.close()
      elRun.disabled = false
      say('连接中断。若流水线仍在跑，请回 DSH 重新获取链接后再看。', true)
    }
  })
})()
