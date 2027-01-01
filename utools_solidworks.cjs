// uTools 自动化助手中建议使用 javascript_reference 里的短入口。
;(() => {
'use strict'
const startedAt = Date.now()
const isNodeModule = typeof module !== 'undefined' && !!module.exports
const root = isNodeModule ? __dirname : 'D:/something_fun/solidworks-script'
const path = require('path')
const { setTimeout, clearTimeout } = require('timers')
const fs = require('fs')
const { spawn } = require('child_process')
const { createInterface } = require('readline')

function card(r) {
  const d = r.dimensions_mm
  if (r.status !== 'success' || !r.strict || !r.batch ||
      r.snapshot?.geometry_source !== 'visible_body_extreme_points' ||
      r.snapshot?.read_errors?.length || r.missing_views?.length ||
      !d || ![d.X,d.Y,d.Z].every(v => Number.isFinite(v) && v >= 0) ||
      !r.combined_image || !fs.existsSync(r.combined_image)) {
    throw new Error(r.msg || '严格测量或九宫格不完整，未复制尺寸')
  }
  const measured = r.mass_properties
  const massConfirmed = measured?.status === 'ok' && measured.scope === 'visible_bodies' &&
    measured.api === 'IMassProperty2' && measured.include_hidden === false
  const value = field => massConfirmed && Number.isFinite(measured[field]) && measured[field] >= 0
    ? measured[field] + (field === 'mass_g' ? ' g' : ' mm³') : '未确认'
  return [
    '【零件全景卡片】',
    '零件名称: ' + r.title,
    '包络尺寸: ' + [d.X,d.Y,d.Z].map(x => x.toFixed(6)).join(' x ') + ' mm',
    '预估质量: ' + value('mass_g'),
    '边界体积: ' + value('volume_mm3'),
    '合成图路径: ' + r.combined_image
  ].join('\n')
}

function createClient(start = spawn, idleMs = 600000, timeoutMs = 120000) {
  let child, pending, idle, tail = ''
  function stop() {
    clearTimeout(idle)
    const old = child
    child = null
    if (old && !old.stdin.destroyed) old.stdin.end('quit\n')
  }
  function open() {
    const p = start(path.join(root, '.venv', 'Scripts', 'python.exe'),
      ['-X','utf8','-u',path.join(root,'sw_extract_info.py'),'--batch','--strict','--stream'],
      { cwd: root, windowsHide: true, stdio: ['pipe','pipe','pipe'] })
    child = p
    function fail(e) {
      if (child !== p) return
      stop()
      pending?.reject(new Error(e.message + '\n' + tail))
    }
    p.on('error', fail)
    p.stdin.on('error', fail)
    p.once('close', code => fail(new Error('测量进程已退出，代码 ' + code)))
    p.stderr.setEncoding('utf8')
    p.stderr.on('data', s => { if (child === p) tail = (tail + s).slice(-2000) })
    const lines = createInterface({input:p.stdout, crlfDelay:Infinity})
    lines.on('error', fail)
    lines.on('line', line => {
      if (child !== p || !pending) return
      try { pending.resolve(JSON.parse(line)) }
      catch (e) { fail(e) }
    })
  }
  async function run(api, started = Date.now()) {
    if (pending) {
      api.showNotification('正在提取，请等待当前操作完成。')
      return
    }
    const cold = !child || child.exitCode !== null || child.stdin.destroyed
    clearTimeout(idle)
    tail = ''
    let timer, result, error, received
    try {
      api.showNotification('正在提取多视图与包络尺寸...')
      if (cold) open()
      result = await new Promise((resolve, reject) => {
        pending = {resolve, reject}
        timer = setTimeout(() => {
          stop()
          reject(new Error('测量超时，请检查 SolidWorks 是否有待处理的对话框'))
        }, timeoutMs)
        child.stdin.write('export\n')
      })
      received = Date.now()
      const text = card(result)
      if (api.copyText(text) === false) throw new Error('复制卡片失败')
      if (api.shellShowItemInFolder(result.combined_image) === false) {
        api.showNotification('卡片已复制，图片路径见卡片。')
      } else {
        api.showNotification('严格测量与九宫格已完成，卡片已复制。用时 ' +
          ((Date.now()-started)/1000).toFixed(3) + ' 秒')
      }
    } catch (e) {
      error = e.message
      api.copyText('提取失败: ' + error)
      api.showNotification('提取失败，已复制错误信息。' + error.split('\n')[0].slice(0,90))
    } finally {
      clearTimeout(timer)
      pending = null
      if (child) {
        idle = setTimeout(stop, idleMs)
        idle.unref?.()
      }
    }
    const timing = {at:new Date().toISOString(), cold, pid:child?.pid, run:result?.run_id,
      status:error ? 'error' : 'success', pythonMs:result?.timings?.total_ms,
      responseMs:received && received-started, totalMs:Date.now()-started}
    try {
      const dir = path.join(root, 'output_debug')
      fs.mkdirSync(dir, {recursive:true})
      fs.appendFileSync(path.join(dir,'utools-timings.jsonl'), JSON.stringify(timing)+'\n')
    } catch (e) { console.warn(e.message) }
    return timing
  }
  return {run, stop}
}
if (isNodeModule) {
  module.exports = { ...createClient(), createClient, card }
} else {
  // 直接粘贴到自动化助手时，编辑器没有 CommonJS 模块变量。
  const key = Symbol.for('solidworks-script.utools.client.v2')
  const host = require('process')
  if (!host[key]) host[key] = createClient()
  return host[key].run(utools, startedAt)
}
})()
