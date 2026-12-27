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
  // 2026-12-27 P2-2 / P2-3
  const elLastRun = $('lastrun'), elLrTitle = $('lr-title'), elLrBody = $('lr-body')
  const elLrResume = $('lr-resume'), elGuide = $('ws-guide')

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
        showLastRun(d.lastRun)
        syncEmptyCards()
        showGuide()
      // 2026-12-27 V-1：不再自动填 cwd（那是插件源码目录）
    })
    .catch(() => { say('连不上本机面板服务，请回 DSH 重新打开', true); elRun.disabled = true })

  function say(text, bad) {
    elMsg.textContent = text
    elMsg.className = bad ? 'msg bad' : 'msg'
  }

  // 2026-12-27 P2-2：把「上次跑到哪」显示出来，并给续跑按钮
  function showLastRun(lr) {
    if (!elLastRun) return
    if (!lr || !lr.totalSteps) { elLastRun.hidden = true; return }
    elLastRun.hidden = false
    const when = lr.finishedAt || lr.startedAt || ''
    const where = lr.failedStep
      ? `失败在 ${lr.failedStep}`
      : `走完 ${lr.totalSteps} 步`
    elLrTitle.textContent = `上次运行 · ${where}`
    elLrBody.textContent = [
      when ? `时间：${when}` : '',
      lr.projectName ? `项目：${lr.projectName}` : '',
      lr.failedStep ? '这不是故障，是缺料或需人工确认，补齐后从这步续跑即可。' : '上次是跑完的。',
    ].filter(Boolean).join(' · ')
    if (lr.resumeFrom && elLrResume) {
      elLrResume.hidden = false
      elLrResume.textContent = `从 ${lr.resumeFrom} 续跑`
      elLrResume.onclick = () => {
        elFrom.value = lr.resumeFrom
        say(`已把「从第几步开始」填成 ${lr.resumeFrom}，确认工作区无误后点「开始运行」`)
        elRun.focus()
      }
    } else if (elLrResume) {
      elLrResume.hidden = true
    }
  }



  // 2026-12-27 V-3：进度区、输出区没内容时收起
  function syncEmptyCards() {
    for (const card of document.querySelectorAll('section.card')) {
      if (card.id === 'lastrun') continue
      const hasSteps = card.querySelector('.steps')?.childElementCount > 0
      const hasLog = (card.querySelector('.log')?.textContent ?? '').trim().length > 0
      const empty = !hasSteps && !hasLog
      card.classList.toggle('empty', empty)
    }
  }

  // 2026-12-27 P2-3：首次引导 —— 别让人直接点「开始运行」把任意目录改造成工作区
  function showGuide() {
    if (!elGuide) return
    const ws = elWs.value.trim()
    if (!ws) {
      // 没填：用中性提示，不要用警告色吓人
      elGuide.textContent = '请填一个专门给这个项目用的目录。里面放「输入文件\\」，'
        + '流水线会在其中建过程文件与成果文件。'
      elGuide.className = 'guide'
      return
    }
    // 已经像工作区的，不唠叨
    const looksLikeWs = /\\输入文件$|\\过程文件$/.test(ws)
    if (looksLikeWs) {
      elGuide.textContent = ''
      elGuide.className = 'guide'
      return
    }
    // 2026-12-27 V-2：只有「填了但不像工作区」才用警告色
    elGuide.textContent = '这个目录看起来还不是工作区。运行会在里面新建 6 个目录、2 个文件；'
      + '如果只是随手填的，请换一个专门目录。'
    elGuide.className = 'guide warn'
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
    syncEmptyCards()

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

  elWs.addEventListener('blur', showGuide)
  elClear.addEventListener('click', () => { elLog.textContent = '' })

  // ---- 运行
  elRun.addEventListener('click', () => {
    const ws = elWs.value.trim()
    if (!ws) { say('请先填写工作区目录', true); elWs.focus(); return }

    // 2026-12-27 P2-4：URL 超过 Node 的 maxHeaderSize 会直接 ECONNRESET，
    // 用户只看到「连接中断」。这里先拦，给一句人话。
    for (const [label, v] of [['工作区目录', elWs.value.trim()], ['项目名称', elProj.value.trim()]]) {
      if (v.length > 200) {
        say(`${label}太长（${v.length} 字符，上限 200）。请缩短后再试。`, true)
        return
      }
    }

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
